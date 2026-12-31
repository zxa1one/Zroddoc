import { previewFamilies } from '../../fonts.js';
import type React from 'react';
import type { DocxDocumentModel, ParagraphBlock, RunFormat, TabStop } from '@intact-office/core';

export const PT_TO_PX = 96 / 72;

export function buildFontStack(fmt: RunFormat): string {
  // Resolve each script separately so a CJK font cannot take the Latin slot
  // when the document's Latin font is unavailable.
  const names = [fmt.fontFamily, fmt.eastAsiaFont].flatMap(name => name ? previewFamilies(name) : []);
  const parts = [...new Set(names)].map(name => JSON.stringify(name));
  const lower = `${fmt.fontFamily ?? ''} ${fmt.eastAsiaFont ?? ''}`.toLowerCase();
  if (lower.includes('宋体') || lower.includes('simsun') || lower.includes('仿宋') || lower.includes('fangsong')) {
    parts.push('"Songti SC"', '"STSong"', 'serif');
  } else if (lower.includes('楷体') || lower.includes('kaiti')) {
    parts.push('"Kaiti SC"', '"STKaiti"', 'serif');
  } else if (lower.includes('times') || lower.includes('cambria') || lower.includes('georgia')) {
    parts.push('"Times New Roman"', '"Songti SC"', 'serif');
  } else if (lower.includes('consolas') || lower.includes('courier')) {
    parts.push('"SF Mono"', 'Menlo', 'monospace');
  } else {
    parts.push('-apple-system', '"PingFang SC"', '"Hiragino Sans GB"', '"Helvetica Neue"', 'sans-serif');
  }
  return parts.join(', ');
}

export function runFormatToCss(fmt: RunFormat): React.CSSProperties {
  const deco: string[] = [];
  if (fmt.underline) deco.push('underline');
  if (fmt.strike) deco.push('line-through');

  return {
    fontFamily: buildFontStack(fmt),
    fontSize: fmt.fontSizePt ? `${Math.round(fmt.fontSizePt * PT_TO_PX * 10) / 10}px` : undefined,
    fontWeight: fmt.bold ? 700 : 400,
    fontStyle: fmt.italic ? 'italic' : 'normal',
    textDecoration: deco.length > 0 ? deco.join(' ') : undefined,
    letterSpacing: fmt.letterSpacingPt ? `${Math.round(fmt.letterSpacingPt * PT_TO_PX * 10) / 10}px` : undefined,
    color: fmt.color,
    backgroundColor: fmt.highlight,
    verticalAlign: fmt.superscript ? 'super' : fmt.subscript ? 'sub' : undefined,
  };
}

export function paragraphStyleToCss(p: ParagraphBlock, inTableCell = false): React.CSSProperties {
  const hasSegments = p.segments.length > 0;
  const baseFmt = runFormatToCss(p.defaultFormat);
  // Never put textDecoration/highlight/verticalAlign on <p> when child runs exist:
  // in CSS, parent text-decoration paints across every descendant and cannot be
  // cancelled by child spans, whereas OOXML <w:pPr><w:rPr> never applies to existing runs.
  const paraFontCss: React.CSSProperties = hasSegments
    ? {
        fontFamily: baseFmt.fontFamily,
        fontSize: baseFmt.fontSize,
      }
    : {
        ...baseFmt,
        backgroundColor: undefined,
      };

  const lineHeight: React.CSSProperties['lineHeight'] =
    p.lineHeightRule === 'exact' && p.lineHeightPt
      ? `${Math.round(p.lineHeightPt * PT_TO_PX * 10) / 10}px`
      : p.lineHeightRule === 'atLeast' && p.lineHeightPt
        ? `${Math.round(Math.max(p.lineHeightPt, (p.defaultFormat.fontSizePt ?? 12) * 1.15) * PT_TO_PX * 10) / 10}px`
        : (p.lineHeight ?? 1.5);

  const b = p.borders;
  return {
    ...paraFontCss,
    textAlign: p.align ?? 'left',
    textIndent: p.indentFirstLinePt ? `${p.indentFirstLinePt * PT_TO_PX}px` : undefined,
    marginLeft: p.indentLeftPt && p.indentLeftPt < 0 ? `${p.indentLeftPt * PT_TO_PX}px` : undefined,
    marginRight: p.indentRightPt && p.indentRightPt < 0 ? `${p.indentRightPt * PT_TO_PX}px` : undefined,
    paddingLeft: p.indentLeftPt && p.indentLeftPt > 0 ? `${p.indentLeftPt * PT_TO_PX}px` : undefined,
    paddingRight: p.indentRightPt && p.indentRightPt > 0 ? `${p.indentRightPt * PT_TO_PX}px` : undefined,
    marginTop: p.spaceBeforePt ? `${p.spaceBeforePt * PT_TO_PX}px` : undefined,
    marginBottom: p.spaceAfterPt !== undefined ? `${p.spaceAfterPt * PT_TO_PX}px` : inTableCell ? '0px' : '8px',
    lineHeight,
    borderTop: b?.top && b.top !== 'none' ? b.top : undefined,
    borderBottom: b?.bottom && b.bottom !== 'none' ? b.bottom : undefined,
    borderLeft: b?.left && b.left !== 'none' ? b.left : undefined,
    borderRight: b?.right && b.right !== 'none' ? b.right : undefined,
    paddingBottom: b?.bottom && b.bottom !== 'none' ? '3px' : undefined,
    orphans: p.widowControl === false ? 1 : undefined,
    widows: p.widowControl === false ? 1 : undefined,
  };
}

/**
 * Resolves the effective character formatting at the active selection range or
 * caret offset so FormatBar buttons and ⌘B/⌘I/⌘U reflect the exact run under
 * the cursor rather than always reading the first run of the paragraph.
 */
export function getFormatAtSelection(
  p: ParagraphBlock,
  range?: { start: number; end: number },
  caretOffset?: number,
): RunFormat {
  const spans: Array<{ start: number; end: number; format: RunFormat }> = [];
  let cursor = 0;
  for (const seg of p.segments) {
    if (seg.kind === 'text') {
      if (seg.trackChange?.type === 'del') continue;
      const len = seg.text.length;
      if (len > 0) {
        spans.push({ start: cursor, end: cursor + len, format: seg.format });
        cursor += len;
      }
    } else if (seg.kind === 'break' && (seg.breakType === 'line' || seg.breakType === 'tab')) {
      cursor += 1;
    }
  }

  if (spans.length === 0) return p.defaultFormat;

  if (range && range.end > range.start) {
    const overlapping = spans.filter((s) => s.end > range.start && s.start < range.end);
    if (overlapping.length === 0) return spans[0].format;
    const base = overlapping[0].format;
    return {
      ...base,
      bold: overlapping.every((s) => Boolean(s.format.bold)),
      italic: overlapping.every((s) => Boolean(s.format.italic)),
      underline: overlapping.every((s) => Boolean(s.format.underline)),
      strike: overlapping.every((s) => Boolean(s.format.strike)),
      superscript: overlapping.every((s) => Boolean(s.format.superscript)),
      subscript: overlapping.every((s) => Boolean(s.format.subscript)),
    };
  }

  if (caretOffset !== undefined) {
    const clamped = Math.max(0, Math.min(cursor, caretOffset));
    // Prefer the character immediately preceding the caret when sitting on a run boundary,
    // matching Microsoft Word's typing-format convention.
    const hit =
      (clamped > 0
        ? spans.find((s) => clamped > s.start && clamped <= s.end)
        : undefined) ??
      spans.find((s) => clamped >= s.start && clamped <= s.end) ??
      spans[spans.length - 1];
    if (hit) return hit.format;
  }

  return spans[0].format;
}

function applyRunFormatToElement(el: HTMLElement, fmt: RunFormat): void {
  const css = runFormatToCss(fmt);
  if (css.fontFamily) el.style.fontFamily = css.fontFamily;
  if (css.fontSize) el.style.fontSize = String(css.fontSize);
  if (css.fontWeight) el.style.fontWeight = String(css.fontWeight);
  if (css.fontStyle) el.style.fontStyle = css.fontStyle;
  if (css.textDecoration) el.style.textDecoration = String(css.textDecoration);
  if (css.letterSpacing) el.style.letterSpacing = String(css.letterSpacing);
  if (css.color) el.style.color = css.color;
  if (css.backgroundColor) el.style.backgroundColor = css.backgroundColor;
  if (css.verticalAlign) el.style.verticalAlign = String(css.verticalAlign);
}

function isNonEditable(node: Node): boolean {
  return node.nodeType === 1 && (node as HTMLElement).getAttribute('data-rich-noneditable') === 'true';
}

function isSentinelBr(node: Node): boolean {
  return node.nodeType === 1 && (node as HTMLElement).getAttribute('data-rich-sentinel') === 'true';
}

function isTabBreak(node: Node): boolean {
  return node.nodeType === 1 && (node as HTMLElement).getAttribute('data-rich-break') === 'tab';
}

function isExplicitLineBreak(node: Node): boolean {
  return node.nodeType === 1 && (node as HTMLElement).getAttribute('data-rich-break') === 'line';
}

function createSentinelBr(doc: Document): HTMLBRElement {
  const br = doc.createElement('br');
  br.setAttribute('data-rich-sentinel', 'true');
  return br;
}

function createLineBreakEl(doc: Document): HTMLBRElement {
  const br = doc.createElement('br');
  br.setAttribute('data-rich-break', 'line');
  return br;
}

/** Tab stops are measured from the text margin. Leaders are paint only and
 * must never contribute extra characters to the contentEditable offsets. */
export function tabAdvance(stops: TabStop[], cursorPx: number, suffixPx: number, widthPx: number) {
  const stop = stops.find(s => s.align !== 'clear' && s.positionPt * PT_TO_PX > cursorPx + 0.5);
  if (!stop) return undefined;
  const align = stop.align;
  const inset = align === 'right' || align === 'decimal' ? suffixPx : align === 'center' ? suffixPx / 2 : 0;
  const target = Math.min(stop.positionPt * PT_TO_PX, widthPx);
  return { width: Math.max(0, target - cursorPx - inset - 0.5), leader: stop.leader };
}

export function layoutTabs(p: HTMLElement, stops?: TabStop[]) {
  if (!stops?.length || !p.clientWidth) return;
  const tabs = [...p.querySelectorAll<HTMLElement>('[data-rich-break="tab"]')];
  if (!tabs.length) return;
  const style = getComputedStyle(p);
  const width = p.clientWidth - (parseFloat(style.paddingRight) || 0);
  const range = p.ownerDocument.createRange();
  for (const tab of tabs) {
    // Measure a zero-width tab so a long leader from the last layout cannot
    // force the tab and its trailing page number onto the following line.
    tab.style.width = '0px';
    delete tab.dataset.leader;
  }
  for (const tab of tabs) {
    const rect = tab.getBoundingClientRect();
    const line = [...p.getClientRects()].find(r =>
      rect.left >= r.left - 1 && rect.left <= r.right + 1 && rect.top >= r.top - 1 && rect.top <= r.bottom + 1);
    if (!line) { tab.style.removeProperty('width'); continue; }
    const scale = line.width / p.offsetWidth || 1;
    const cursor = (rect.left - line.left) / scale;
    const stop = stops.find(s => s.align !== 'clear' && s.positionPt * PT_TO_PX > cursor + 0.5);
    if (!stop) { tab.style.removeProperty('width'); continue; }
    let suffix = 0;
    let next: ChildNode | null = tab.nextSibling;
    while (next) {
      if (next.nodeName === 'BR' || isTabBreak(next) || (next as HTMLElement).classList?.contains('pilcrow-mark')) break;
      range.selectNodeContents(next);
      if (stop.align === 'decimal') {
        const first = next.nodeType === Node.TEXT_NODE ? next : next.firstChild;
        const decimal = first?.textContent?.search(/[.,]/) ?? -1;
        if (first?.nodeType === Node.TEXT_NODE && decimal >= 0) {
          range.setEnd(first, decimal);
          suffix += range.getBoundingClientRect().width / scale;
          break;
        }
      }
      suffix += range.getBoundingClientRect().width / scale;
      next = next.nextSibling;
    }
    const advance = tabAdvance(stops, cursor, suffix, width);
    if (!advance) continue;
    tab.style.width = advance.width + 'px';
    if (advance.leader) tab.dataset.leader = advance.leader;
  }
}

function createTabEl(doc: Document): HTMLSpanElement {
  const span = doc.createElement('span');
  span.className = 'rich-tab';
  span.setAttribute('data-rich-break', 'tab');
  span.setAttribute('contenteditable', 'false');
  span.textContent = '\t';
  return span;
}

function hasAnyMeaningfulContentAfter(node: Node, root: HTMLElement): boolean {
  let scope: Node | null = node;
  while (scope && scope !== root) {
    let curr: Node | null = scope.nextSibling;
    while (curr) {
      if (isSentinelBr(curr)) {
        curr = curr.nextSibling;
        continue;
      }
      if (curr.nodeType === 3) {
        if ((curr.nodeValue ?? '').length > 0) return true;
      } else if (curr.nodeType === 1) {
        if (!isNonEditable(curr) || (curr as HTMLElement).textContent) return true;
      }
      curr = curr.nextSibling;
    }
    scope = scope.parentNode;
  }
  return false;
}

function findLastMeaningfulLeaf(node: Node): Node | null {
  for (let i = node.childNodes.length - 1; i >= 0; i--) {
    const child = node.childNodes[i];
    if (isSentinelBr(child)) continue;
    if (child.nodeType === 3) {
      if ((child.nodeValue ?? '').length > 0) return child;
      continue;
    }
    if (child.nodeType === 1) {
      if (isNonEditable(child) || isTabBreak(child) || child.nodeName === 'BR') {
        return child;
      }
      const deep = findLastMeaningfulLeaf(child);
      if (deep) return deep;
    }
  }
  return null;
}

/**
 * Projects a ParagraphBlock's full styled runs, revisions, hyperlinks, inline
 * images, OMML equations, footnotes, and breaks directly into a contentEditable
 * host element without React managing its children.
 * Returns the count of protected non-editable inline elements projected.
 */
export function renderRichParagraphInto(
  container: HTMLElement,
  p: ParagraphBlock,
  media: DocxDocumentModel['media'],
  livePageNumber?: string,
  liveTotalPages?: string,
): number {
  const doc = container.ownerDocument;
  const frag = doc.createDocumentFragment();
  let protectedCount = 0;

  if (p.listMarker) {
    const marker = doc.createElement('span');
    marker.className = 'list-marker';
    marker.setAttribute('contenteditable', 'false');
    marker.setAttribute('data-rich-noneditable', 'true');
    marker.textContent = `${p.listMarker} `;
    frag.appendChild(marker);
    protectedCount++;
  }

  let hasEditableText = false;
  let lastWasLineBreak = false;
  let lastWasNonEditable = false;

  for (const seg of p.segments) {
    if (seg.kind === 'text') {
      if (seg.trackChange?.type === 'del') {
        const del = doc.createElement('del');
        del.className = 'seg-del';
        del.setAttribute('contenteditable', 'false');
        del.setAttribute('data-rich-noneditable', 'true');
        del.title = `删除修订 · ${seg.trackChange.author ?? '未知作者'} ${seg.trackChange.date ?? ''}`;
        applyRunFormatToElement(del, seg.format);
        del.textContent = seg.text;
        frag.appendChild(del);
        protectedCount++;
        lastWasLineBreak = false;
        lastWasNonEditable = true;
        continue;
      }

      const el =
        seg.trackChange?.type === 'ins'
          ? doc.createElement('ins')
          : doc.createElement('span');
      el.setAttribute('data-rich-editable', 'text');
      applyRunFormatToElement(el, seg.format);

      if (seg.trackChange?.type === 'ins') {
        el.className = 'seg-ins';
        el.title = `新增修订 · ${seg.trackChange.author ?? '未知作者'} ${seg.trackChange.date ?? ''}`;
      } else if (seg.hyperlink) {
        el.className = 'rich-hyperlink';
        el.setAttribute('data-hyperlink', seg.hyperlink);
        el.title = `⌘ + 点击打开链接：${seg.hyperlink}`;
      }
      el.textContent = seg.text;
      frag.appendChild(el);
      if (seg.text.length > 0) hasEditableText = true;
      lastWasLineBreak = false;
      lastWasNonEditable = false;
      continue;
    }

    if (seg.kind === 'image') {
      const asset = seg.mediaPath ? media[seg.mediaPath] : undefined;
      if (!asset) {
        const chip = doc.createElement('span');
        chip.className = 'protected-chip';
        chip.setAttribute('contenteditable', 'false');
        chip.setAttribute('data-rich-noneditable', 'true');
        chip.textContent = `图片: ${seg.alt ?? seg.relId}`;
        frag.appendChild(chip);
      } else {
        const curW = seg.widthPx ?? 320;
        const wrapClass = seg.wrapMode && seg.wrapMode !== 'inline' ? ` wrap-${seg.wrapMode}` : '';
        const box = doc.createElement('span');
        box.className = `doc-image-box${wrapClass}`;
        box.setAttribute('contenteditable', 'false');
        box.setAttribute('data-rich-noneditable', 'true');
        box.setAttribute('data-image-rel-id', seg.relId);
        box.title = '点击图片调整尺寸或文字环绕';
        const img = doc.createElement('img');
        img.src = asset.dataUrl;
        img.alt = seg.alt ?? 'Embedded image';
        img.className = 'doc-inline-image';
        img.style.width = `${curW}px`;
        if (seg.heightPx) img.style.aspectRatio = `${curW} / ${seg.heightPx}`;
        box.appendChild(img);
        frag.appendChild(box);
      }
      protectedCount++;
      lastWasLineBreak = false;
      lastWasNonEditable = true;
      continue;
    }

    if (seg.kind === 'field') {
      const chip = doc.createElement('span');
      chip.className = 'live-page-field';
      chip.setAttribute('contenteditable', 'false');
      chip.setAttribute('data-rich-noneditable', 'true');
      chip.title = seg.fieldKind === 'page' ? 'Word 动态页码域 (PAGE)' : 'Word 总页数域 (NUMPAGES)';
      applyRunFormatToElement(chip, seg.format);
      chip.textContent = (seg.fieldKind === 'page' ? livePageNumber : liveTotalPages) ?? seg.fallbackText;
      frag.appendChild(chip);
      protectedCount++;
      lastWasLineBreak = false;
      lastWasNonEditable = true;
      continue;
    }

    if (seg.kind === 'protected') {
      if (seg.category === 'equation' && seg.mathHtml) {
        const box = doc.createElement('span');
        box.className = 'omml-locked-box';
        box.setAttribute('contenteditable', 'false');
        box.setAttribute('data-rich-noneditable', 'true');
        box.title = '微软 OMML 数学公式 · 原 XML 锁定 0 破坏';
        box.innerHTML = seg.mathHtml;
        frag.appendChild(box);
      } else if (seg.category === 'footnote') {
        const sup = doc.createElement('sup');
        sup.className = 'footnote-ref-chip';
        sup.setAttribute('contenteditable', 'false');
        sup.setAttribute('data-rich-noneditable', 'true');
        sup.title = seg.detail ?? seg.label;
        sup.textContent = seg.label;
        frag.appendChild(sup);
      } else {
        const chip = doc.createElement('span');
        chip.className = 'protected-chip';
        chip.setAttribute('contenteditable', 'false');
        chip.setAttribute('data-rich-noneditable', 'true');
        chip.title = seg.detail ?? '受保护微软节点，保存时一字节不动';
        chip.textContent = seg.label;
        frag.appendChild(chip);
      }
      protectedCount++;
      lastWasLineBreak = false;
      lastWasNonEditable = true;
      continue;
    }

    if (seg.kind === 'break') {
      if (seg.breakType === 'page') {
        const pb = doc.createElement('span');
        pb.className = 'page-break-line';
        pb.setAttribute('contenteditable', 'false');
        pb.setAttribute('data-rich-noneditable', 'true');
        pb.textContent = '分页符';
        frag.appendChild(pb);
        protectedCount++;
        lastWasLineBreak = false;
        lastWasNonEditable = true;
      } else if (seg.breakType === 'tab') {
        frag.appendChild(createTabEl(doc));
        hasEditableText = true;
        lastWasLineBreak = false;
        lastWasNonEditable = false;
      } else {
        frag.appendChild(createLineBreakEl(doc));
        hasEditableText = true;
        lastWasLineBreak = true;
        lastWasNonEditable = false;
      }
    }
  }

  if (!hasEditableText || lastWasLineBreak || lastWasNonEditable) {
    frag.appendChild(createSentinelBr(doc));
  }

  container.replaceChildren(frag);
  layoutTabs(container, p.tabStops);
  container.classList.toggle('is-empty', !hasEditableText && protectedCount === (p.listMarker ? 1 : 0));
  return protectedCount;
}

/**
 * Ensures an empty paragraph or one ending in a hard line break retains a
 * trailing sentinel <br> so the browser renders a clickable caret line.
 */
export function ensureTrailingSentinel(root: HTMLElement): void {
  const doc = root.ownerDocument;
  // Remove stale sentinels that are no longer at the end.
  const sentinels = Array.from(root.querySelectorAll('br[data-rich-sentinel="true"]'));
  for (let i = 0; i < sentinels.length; i++) {
    const s = sentinels[i];
    if (s !== root.lastChild) s.remove();
  }

  const lastLeaf = findLastMeaningfulLeaf(root);
  const needsSentinel =
    !lastLeaf ||
    isExplicitLineBreak(lastLeaf) ||
    isNonEditable(lastLeaf) ||
    (lastLeaf.nodeType === 1 && lastLeaf.nodeName === 'BR' && !isSentinelBr(lastLeaf));

  const last = root.lastChild;
  if (needsSentinel) {
    if (!last || !isSentinelBr(last)) {
      root.appendChild(createSentinelBr(doc));
    }
  } else if (last && isSentinelBr(last)) {
    last.remove();
  }

  const text = extractPlainText(root);
  const hasVisibleNonListProtected = Array.from(root.children).some(
    (el) => isNonEditable(el) && !el.classList.contains('list-marker'),
  );
  root.classList.toggle('is-empty', text.length === 0 && !hasVisibleNonListProtected);
}

function isBlockWrapper(node: Node): boolean {
  if (node.nodeType !== 1) return false;
  const tag = (node as HTMLElement).tagName;
  return tag === 'DIV' || tag === 'P';
}

/**
 * Extracts the exact editable UTF-16 plainText string from the rich DOM,
 * skipping locked/non-editable inline elements and sentinel <br>s.
 */
export function extractPlainText(root: HTMLElement): string {
  let out = '';

  const walk = (parent: Node) => {
    const children = parent.childNodes;
    for (let i = 0; i < children.length; i++) {
      const child = children[i];
      if (isNonEditable(child) || isSentinelBr(child)) continue;

      if (child.nodeType === 3) {
        out += child.nodeValue ?? '';
        continue;
      }

      if (child.nodeType !== 1) continue;
      const el = child as HTMLElement;

      if (isTabBreak(el)) {
        out += '\t';
        continue;
      }

      if (el.tagName === 'BR') {
        if (isExplicitLineBreak(el) || hasAnyMeaningfulContentAfter(el, root)) {
          out += '\n';
        }
        continue;
      }

      if (isBlockWrapper(el)) {
        if (out.length > 0 && !out.endsWith('\n')) out += '\n';
        walk(el);
        continue;
      }

      walk(el);
    }
  };

  walk(root);
  return out;
}

/**
 * Converts a DOM (Node, offset) caret/selection boundary inside `root` into
 * the exact UTF-16 offset in `extractPlainText(root)`.
 */
export function domPositionToOffset(root: HTMLElement, targetNode: Node, targetOffset: number): number {
  let acc = 0;
  let found = false;

  const walk = (parent: Node) => {
    if (found) return;

    if (parent === targetNode) {
      if (parent.nodeType === 3) {
        acc += Math.max(0, Math.min(targetOffset, (parent.nodeValue ?? '').length));
        found = true;
        return;
      }
      const limit = Math.max(0, Math.min(targetOffset, parent.childNodes.length));
      for (let i = 0; i < limit; i++) {
        measureSubtree(parent.childNodes[i]);
      }
      found = true;
      return;
    }

    const children = parent.childNodes;
    for (let i = 0; i < children.length; i++) {
      if (found) return;
      const child = children[i];

      if (isNonEditable(child)) {
        if (child === targetNode || child.contains(targetNode)) {
          found = true;
          return;
        }
        continue;
      }
      if (isSentinelBr(child)) {
        if (child === targetNode) {
          found = true;
          return;
        }
        continue;
      }

      if (child.nodeType === 3) {
        if (child === targetNode) {
          acc += Math.max(0, Math.min(targetOffset, (child.nodeValue ?? '').length));
          found = true;
          return;
        }
        acc += (child.nodeValue ?? '').length;
        continue;
      }

      if (child.nodeType !== 1) continue;
      const el = child as HTMLElement;

      if (isTabBreak(el)) {
        if (el === targetNode || el.contains(targetNode)) {
          if (targetOffset > 0 && el === targetNode) acc += 1;
          found = true;
          return;
        }
        acc += 1;
        continue;
      }

      if (el.tagName === 'BR') {
        if (el === targetNode) {
          found = true;
          return;
        }
        if (isExplicitLineBreak(el) || hasAnyMeaningfulContentAfter(el, root)) {
          acc += 1;
        }
        continue;
      }

      if (isBlockWrapper(el)) {
        if (acc > 0) acc += 1;
        walk(el);
        continue;
      }

      walk(el);
    }
  };

  const measureSubtree = (node: Node) => {
    if (isNonEditable(node) || isSentinelBr(node)) return;
    if (node.nodeType === 3) {
      acc += (node.nodeValue ?? '').length;
      return;
    }
    if (node.nodeType !== 1) return;
    const el = node as HTMLElement;
    if (isTabBreak(el)) {
      acc += 1;
      return;
    }
    if (el.tagName === 'BR') {
      if (isExplicitLineBreak(el) || hasAnyMeaningfulContentAfter(el, root)) acc += 1;
      return;
    }
    if (isBlockWrapper(el) && acc > 0) acc += 1;
    for (let i = 0; i < el.childNodes.length; i++) {
      measureSubtree(el.childNodes[i]);
    }
  };

  walk(root);
  return acc;
}

/**
 * Converts a UTF-16 offset in `extractPlainText(root)` back to a valid DOM
 * `(Node, offset)` caret position inside `root`.
 */
export function offsetToDomPosition(root: HTMLElement, targetOffset: number): { node: Node; offset: number } {
  const goal = Math.max(0, targetOffset);
  let acc = 0;
  let lastEditablePos: { node: Node; offset: number } | null = null;
  let firstAnchorPos: { node: Node; offset: number } | null = null;

  // Compute safe default right after any leading list-marker (and before sentinel <br>).
  let startChildIndex = 0;
  while (
    startChildIndex < root.childNodes.length &&
    isNonEditable(root.childNodes[startChildIndex]) &&
    (root.childNodes[startChildIndex] as HTMLElement).classList?.contains('list-marker')
  ) {
    startChildIndex++;
  }
  firstAnchorPos = { node: root, offset: startChildIndex };

  const walk = (parent: Node): { node: Node; offset: number } | null => {
    const children = parent.childNodes;
    for (let i = 0; i < children.length; i++) {
      const child = children[i];
      if (isNonEditable(child) || isSentinelBr(child)) continue;

      if (child.nodeType === 3) {
        const len = (child.nodeValue ?? '').length;
        if (goal <= acc + len) {
          return { node: child, offset: goal - acc };
        }
        acc += len;
        lastEditablePos = { node: child, offset: len };
        continue;
      }

      if (child.nodeType !== 1) continue;
      const el = child as HTMLElement;

      if (isTabBreak(el) || (el.tagName === 'BR' && (isExplicitLineBreak(el) || hasAnyMeaningfulContentAfter(el, root)))) {
        if (goal === acc) {
          return { node: parent, offset: i };
        }
        acc += 1;
        lastEditablePos = { node: parent, offset: i + 1 };
        if (goal === acc) {
          // If the next sibling starts with an editable text node, land inside it for smooth typing.
          const next = children[i + 1];
          if (next?.nodeType === 3) return { node: next, offset: 0 };
          if (next?.nodeType === 1 && !isNonEditable(next) && !isSentinelBr(next) && next.firstChild?.nodeType === 3) {
            return { node: next.firstChild, offset: 0 };
          }
          return lastEditablePos;
        }
        continue;
      }

      if (isBlockWrapper(el) && acc > 0) {
        if (goal === acc) return { node: parent, offset: i };
        acc += 1;
      }

      const inner = walk(el);
      if (inner) return inner;
    }
    return null;
  };

  return walk(root) ?? lastEditablePos ?? firstAnchorPos;
}

export function getSelectionOffsets(root: HTMLElement): { start: number; end: number } | null {
  const sel = root.ownerDocument.getSelection();
  if (!sel || sel.rangeCount === 0) return null;
  const range = sel.getRangeAt(0);
  if (!root.contains(range.startContainer) || !root.contains(range.endContainer)) return null;
  const a = domPositionToOffset(root, range.startContainer, range.startOffset);
  const b = domPositionToOffset(root, range.endContainer, range.endOffset);
  return a <= b ? { start: a, end: b } : { start: b, end: a };
}

export function setSelectionOffsets(root: HTMLElement, start: number, end = start): Range | null {
  const sel = root.ownerDocument.getSelection();
  if (!sel) return null;
  const len = extractPlainText(root).length;
  const clampedStart = Math.max(0, Math.min(len, start));
  const clampedEnd = Math.max(clampedStart, Math.min(len, end));
  const startPos = offsetToDomPosition(root, clampedStart);
  const endPos = clampedEnd === clampedStart ? startPos : offsetToDomPosition(root, clampedEnd);

  const range = root.ownerDocument.createRange();
  try {
    range.setStart(startPos.node, startPos.offset);
    range.setEnd(endPos.node, endPos.offset);
    sel.removeAllRanges();
    sel.addRange(range);
    return range;
  } catch {
    return null;
  }
}

function getEditableSelectionRange(root: HTMLElement): Range | null {
  const sel = root.ownerDocument.getSelection();
  if (!sel || sel.rangeCount === 0) return null;
  const range = sel.getRangeAt(0);
  if (!root.contains(range.startContainer) || !root.contains(range.endContainer)) return null;
  return range;
}

/**
 * Inserts clean plain text at the current selection (used for Paste), mapping
 * \n to explicit line breaks and \t to tab spans while preserving the surrounding
 * run's inline formatting.
 */
export function insertPlainTextAtSelection(root: HTMLElement, rawText: string): boolean {
  const range = getEditableSelectionRange(root);
  if (!range) return false;
  const doc = root.ownerDocument;
  const text = rawText.replace(/\r\n?/g, '\n');

  range.deleteContents();

  const parts = text.split(/(\n|\t)/);
  let lastInserted: Node | null = null;
  const workRange = range.cloneRange();

  for (const part of parts) {
    if (!part) continue;
    let node: Node;
    if (part === '\n') {
      node = createLineBreakEl(doc);
    } else if (part === '\t') {
      node = createTabEl(doc);
    } else {
      node = doc.createTextNode(part);
    }
    workRange.insertNode(node);
    workRange.setStartAfter(node);
    workRange.collapse(true);
    lastInserted = node;
  }

  ensureTrailingSentinel(root);

  const sel = doc.getSelection();
  if (sel && lastInserted) {
    const caret = doc.createRange();
    if (lastInserted.nodeType === 3) {
      caret.setStart(lastInserted, (lastInserted.nodeValue ?? '').length);
    } else {
      caret.setStartAfter(lastInserted);
    }
    caret.collapse(true);
    sel.removeAllRanges();
    sel.addRange(caret);
  }
  return true;
}

export function insertLineBreakAtSelection(root: HTMLElement): boolean {
  const range = getEditableSelectionRange(root);
  if (!range) return false;
  const doc = root.ownerDocument;
  range.deleteContents();

  const br = createLineBreakEl(doc);
  range.insertNode(br);
  ensureTrailingSentinel(root);

  const sel = doc.getSelection();
  if (sel) {
    const caret = doc.createRange();
    caret.setStartAfter(br);
    caret.collapse(true);
    sel.removeAllRanges();
    sel.addRange(caret);
  }
  return true;
}

export function insertTabAtSelection(root: HTMLElement): boolean {
  const range = getEditableSelectionRange(root);
  if (!range) return false;
  const doc = root.ownerDocument;
  range.deleteContents();

  const tab = createTabEl(doc);
  range.insertNode(tab);
  ensureTrailingSentinel(root);

  const sel = doc.getSelection();
  if (sel) {
    const caret = doc.createRange();
    caret.setStartAfter(tab);
    caret.collapse(true);
    sel.removeAllRanges();
    sel.addRange(caret);
  }
  return true;
}

/**
 * Prevents Backspace or Delete from visually stripping a locked non-editable
 * inline node (<del>, OMML equation, inline image, footnote, protected chip),
 * stepping the caret safely past it instead.
 */
export function stepOverAdjacentProtected(root: HTMLElement, direction: 'backward' | 'forward'): boolean {
  const range = getEditableSelectionRange(root);
  if (!range || !range.collapsed) return false;

  const findAdjacentSibling = (node: Node, offset: number): Node | null => {
    if (node.nodeType === 3) {
      const len = (node.nodeValue ?? '').length;
      if (direction === 'backward' && offset > 0) return null;
      if (direction === 'forward' && offset < len) return null;
      let curr: Node | null = node;
      while (curr && curr !== root) {
        const sib = direction === 'backward' ? curr.previousSibling : curr.nextSibling;
        if (sib) return sib;
        curr = curr.parentNode;
      }
      return null;
    }
    if (node.nodeType === 1) {
      const idx = direction === 'backward' ? offset - 1 : offset;
      if (idx >= 0 && idx < node.childNodes.length) {
        return node.childNodes[idx];
      }
      let curr: Node | null = node;
      while (curr && curr !== root) {
        const sib = direction === 'backward' ? curr.previousSibling : curr.nextSibling;
        if (sib) return sib;
        curr = curr.parentNode;
      }
    }
    return null;
  };

  let adjacent = findAdjacentSibling(range.startContainer, range.startOffset);
  while (adjacent && adjacent.nodeType === 3 && (adjacent.nodeValue ?? '').length === 0) {
    adjacent = direction === 'backward' ? adjacent.previousSibling : adjacent.nextSibling;
  }
  if (!adjacent || !isNonEditable(adjacent)) return false;
  // Never intercept Backspace against the leading list marker; caller handles merge at offset 0.
  if ((adjacent as HTMLElement).classList?.contains('list-marker')) return false;

  const sel = root.ownerDocument.getSelection();
  if (!sel) return false;
  const nextRange = root.ownerDocument.createRange();
  if (direction === 'backward') {
    nextRange.setStartBefore(adjacent);
  } else {
    nextRange.setStartAfter(adjacent);
  }
  nextRange.collapse(true);
  sel.removeAllRanges();
  sel.addRange(nextRange);
  return true;
}

/**
 * Determines whether the collapsed caret is visually positioned on the first or
 * last rendered line of `root` so ArrowUp / ArrowDown can seamlessly move focus
 * to adjacent paragraphs from any horizontal column.
 */
export function isCaretOnBoundaryLine(root: HTMLElement, edge: 'first' | 'last'): boolean {
  const range = getEditableSelectionRange(root);
  if (!range || !range.collapsed) return false;

  if (edge === 'first' && root.scrollTop > 2) return false;
  if (edge === 'last' && root.scrollHeight - root.clientHeight - root.scrollTop > 2) return false;

  const offsets = getSelectionOffsets(root);
  if (!offsets) return false;
  const totalLen = extractPlainText(root).length;
  if (totalLen === 0) return true;
  if (edge === 'first' && offsets.start === 0) return true;
  if (edge === 'last' && offsets.end === totalLen) return true;

  const rects = range.getClientRects();
  let caretRect = rects.length > 0 ? rects[0] : range.getBoundingClientRect();
  if (caretRect.height === 0 && caretRect.width === 0) {
    // Empty line or element boundary: probe adjacent character when available.
    const probe = root.ownerDocument.createRange();
    if (edge === 'first' && offsets.start > 0) {
      const p1 = offsetToDomPosition(root, offsets.start - 1);
      const p2 = offsetToDomPosition(root, offsets.start);
      try {
        probe.setStart(p1.node, p1.offset);
        probe.setEnd(p2.node, p2.offset);
        caretRect = probe.getBoundingClientRect();
      } catch {
        return false;
      }
    } else if (edge === 'last' && offsets.end < totalLen) {
      const p1 = offsetToDomPosition(root, offsets.end);
      const p2 = offsetToDomPosition(root, offsets.end + 1);
      try {
        probe.setStart(p1.node, p1.offset);
        probe.setEnd(p2.node, p2.offset);
        caretRect = probe.getBoundingClientRect();
      } catch {
        return false;
      }
    } else {
      return false;
    }
  }

  const rootRect = root.getBoundingClientRect();
  const lineH = Math.max(14, caretRect.height || 20);
  if (edge === 'first') {
    return caretRect.top - rootRect.top < lineH * 0.85;
  }
  return rootRect.bottom - caretRect.bottom < lineH * 0.85;
}

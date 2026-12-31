import { findChild, getAttr, type XmlElement } from '../xml/surgicalXml.js';

export function pageFieldKind(instr: string): 'page' | 'numpages' | undefined {
  const type = /^\s*(PAGE|NUMPAGES)\b/i.exec(instr)?.[1].toUpperCase();
  return type === 'PAGE' ? 'page' : type === 'NUMPAGES' ? 'numpages' : undefined;
}

/** Both the reader and writer see page fields as zero-width protected objects.
 * A run may contain markers, instructions, cached results AND ordinary text. */
export function paragraphFields(paragraph: XmlElement) {
  const hidden = new Set<XmlElement>();
  const display = new Map<XmlElement, { fieldKind: 'page' | 'numpages'; fallbackText: string }>();
  const spans: { start: number; end: number }[] = [];
  const pageSpans: { start: number; end: number; kind: 'page' | 'numpages' }[] = [];
  const stack: { start: number; instr: string; result: boolean; emitted: boolean }[] = [];
  function visit(parent: XmlElement) {
    for (const node of parent.children) {
      if (node.name === 'w:sdt') {
        const content = findChild(node, 'w:sdtContent');
        if (content) visit(content);
      } else if (['w:ins', 'w:smartTag', 'w:hyperlink'].includes(node.name)) {
        visit(node);
      } else if (node.name === 'w:fldSimple') {
        const kind = pageFieldKind(getAttr(node, 'instr') ?? '');
        if (kind) {
          hidden.add(node);
          pageSpans.push({ start: node.start, end: node.end, kind });
        } else visit(node);
      } else if (node.name === 'w:r') {
        for (const el of node.children) {
          const current = stack[stack.length - 1];
          if (el.name === 'w:fldChar') {
            const kind = getAttr(el, 'fldCharType');
            if (kind === 'begin') stack.push({ start: el.start, instr: '', result: false, emitted: false });
            if (kind === 'separate' && current) current.result = true;
            if (kind === 'end' && current) {
              stack.pop();
              spans.push({ start: current.start, end: el.end });
              const fieldKind = pageFieldKind(current.instr);
              if (fieldKind) pageSpans.push({ start: current.start, end: el.end, kind: fieldKind });
              if (fieldKind && !current.emitted) display.set(el, { fieldKind, fallbackText: '1' });
            }
          } else if (el.name === 'w:instrText' && current && !current.result) {
            current.instr += el.directText;
          } else if (current && el.name !== 'w:rPr') {
            const fieldKind = pageFieldKind(current.instr);
            if (!current.result || fieldKind) hidden.add(el);
            if (current.result && fieldKind && !current.emitted && el.name === 'w:t') {
              display.set(el, { fieldKind, fallbackText: el.directText || '1' });
              current.emitted = true;
            }
          }
        }
      }
    }
  }
  visit(paragraph);
  for (const field of stack) spans.push({ start: field.start, end: paragraph.closeTagStart });
  return { hidden, display, spans, pageSpans };
}

/** Enumerate block-level controls without entering drawings and nested text boxes. */
export function storyParagraphs(root: XmlElement): XmlElement[] {
  const paragraphs: XmlElement[] = [];
  for (const node of root.children) {
    if (node.name === 'w:p') paragraphs.push(node);
    if (node.name === 'w:sdt') {
      const content = findChild(node, 'w:sdtContent');
      if (content) paragraphs.push(...storyParagraphs(content));
    }
  }
  return paragraphs;
}

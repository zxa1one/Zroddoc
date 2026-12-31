/**
 * Span-Aware Surgical XML Parser, Validator, and Patcher.
 *
 * Unlike traditional XML-to-JSON libraries that re-serialize an entire file
 * (destroying attribute ordering, whitespace, unknown namespaces, and Microsoft
 * OOXML compatibility extensions), this parser records exact UTF-16 character
 * offsets for every element so edits are applied as minimal in-place string
 * splices. 99%+ of the original XML remains character-for-character untouched.
 */

export interface XmlElement {
  name: string;
  localName: string;
  attrs: Record<string, string>;
  rawAttrs: string;
  start: number;
  openTagEnd: number;
  closeTagStart: number;
  end: number;
  selfClosing: boolean;
  children: XmlElement[];
  /** Decoded concatenated direct text nodes (outside child elements). */
  directText: string;
}

export interface XmlPatch {
  start: number;
  end: number;
  replacement: string;
}

export function unescapeXml(input: string): string {
  if (!input.includes('&')) return input;
  return input.replace(/&(#x[0-9a-fA-F]+|#[0-9]+|amp|lt|gt|quot|apos);/g, (full, entity) => {
    switch (entity) {
      case 'amp':
        return '&';
      case 'lt':
        return '<';
      case 'gt':
        return '>';
      case 'quot':
        return '"';
      case 'apos':
        return "'";
      default:
        if (entity.startsWith('#x')) {
          const cp = Number.parseInt(entity.slice(2), 16);
          return cp >= 0 && cp <= 0x10ffff ? String.fromCodePoint(cp) : full;
        }
        if (entity.startsWith('#')) {
          const cp = Number.parseInt(entity.slice(1), 10);
          return cp >= 0 && cp <= 0x10ffff ? String.fromCodePoint(cp) : full;
        }
        return full;
    }
  });
}

export function cleanXmlText(input: string): string {
  // Normalize pasted separators, drop disallowed XML 1.0 controls and isolated surrogates.
  return input.replace(/\r\n?|\u000b|\u000c/g, '\n')
    .replace(/[\u0000-\u0008\u000e-\u001f\ud800-\udfff\ufffe\uffff]/gu, '');
}

export function escapeXmlText(input: string): string {
  return cleanXmlText(input)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}

export function escapeXmlAttr(input: string): string {
  return escapeXmlText(input).replace(/"/g, '&quot;').replace(/'/g, '&apos;');
}

function getLocalName(name: string): string {
  const idx = name.indexOf(':');
  return idx === -1 ? name : name.slice(idx + 1);
}

function parseAttributes(raw: string): Record<string, string> {
  const attrs: Record<string, string> = {};
  const re = /([^\s=/>]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;
  let m: RegExpExecArray | null;
  while ((m = re.exec(raw)) !== null) {
    const key = m[1];
    const val = m[2] !== undefined ? m[2] : m[3] ?? '';
    attrs[key] = unescapeXml(val);
  }
  return attrs;
}

function findTagClose(xml: string, start: number): number {
  let i = start;
  let quote: string | null = null;
  while (i < xml.length) {
    const ch = xml[i];
    if (quote) {
      if (ch === quote) quote = null;
    } else if (ch === '"' || ch === "'") {
      quote = ch;
    } else if (ch === '>') {
      return i;
    }
    i++;
  }
  return -1;
}

export interface ParseXmlResult {
  root: XmlElement | null;
  error?: string;
}

export function parseXml(xml: string): ParseXmlResult {
  const stack: XmlElement[] = [];
  let root: XmlElement | null = null;
  let i = 0;
  const len = xml.length;

  while (i < len) {
    const lt = xml.indexOf('<', i);
    if (lt === -1) {
      if (stack.length > 0 && i < len) {
        stack[stack.length - 1].directText += unescapeXml(xml.slice(i));
      }
      break;
    }

    if (lt > i && stack.length > 0) {
      stack[stack.length - 1].directText += unescapeXml(xml.slice(i, lt));
    }

    // Comment
    if (xml.startsWith('<!--', lt)) {
      const end = xml.indexOf('-->', lt + 4);
      if (end === -1) return { root: null, error: `Unclosed XML comment at offset ${lt}` };
      i = end + 3;
      continue;
    }

    // CDATA
    if (xml.startsWith('<![CDATA[', lt)) {
      const end = xml.indexOf(']]>', lt + 9);
      if (end === -1) return { root: null, error: `Unclosed CDATA section at offset ${lt}` };
      if (stack.length > 0) {
        stack[stack.length - 1].directText += xml.slice(lt + 9, end);
      }
      i = end + 3;
      continue;
    }

    // Processing Instruction <?...?>
    if (xml.startsWith('<?', lt)) {
      const end = xml.indexOf('?>', lt + 2);
      if (end === -1) return { root: null, error: `Unclosed processing instruction at offset ${lt}` };
      i = end + 2;
      continue;
    }

    // DOCTYPE or other declaration <! ... >
    if (xml.startsWith('<!', lt)) {
      let depth = 1;
      let j = lt + 2;
      let quote: string | null = null;
      while (j < len && depth > 0) {
        const ch = xml[j];
        if (quote) {
          if (ch === quote) quote = null;
        } else if (ch === '"' || ch === "'") {
          quote = ch;
        } else if (ch === '<') {
          depth++;
        } else if (ch === '>') {
          depth--;
        }
        j++;
      }
      if (depth !== 0) return { root: null, error: `Unclosed XML declaration at offset ${lt}` };
      i = j;
      continue;
    }

    // Closing tag </name>
    if (xml[lt + 1] === '/') {
      const gt = xml.indexOf('>', lt + 2);
      if (gt === -1) return { root: null, error: `Unclosed closing tag at offset ${lt}` };
      const closeName = xml.slice(lt + 2, gt).trim();
      const top = stack.pop();
      if (!top) {
        return { root: null, error: `Unexpected closing tag </${closeName}> at offset ${lt}` };
      }
      if (top.name !== closeName) {
        return {
          root: null,
          error: `Mismatched closing tag </${closeName}> for <${top.name}> at offset ${lt}`,
        };
      }
      top.closeTagStart = lt;
      top.end = gt + 1;
      i = gt + 1;
      continue;
    }

    // Opening or self-closing tag
    const gt = findTagClose(xml, lt + 1);
    if (gt === -1) return { root: null, error: `Unclosed opening tag at offset ${lt}` };

    const selfClosing = xml[gt - 1] === '/';
    const inside = xml.slice(lt + 1, selfClosing ? gt - 1 : gt);
    const spaceMatch = inside.search(/[\s\r\n\t]/);
    const name = spaceMatch === -1 ? inside : inside.slice(0, spaceMatch);
    if (!name) return { root: null, error: `Empty tag name at offset ${lt}` };
    const rawAttrs = spaceMatch === -1 ? '' : inside.slice(spaceMatch);

    const elem: XmlElement = {
      name,
      localName: getLocalName(name),
      attrs: rawAttrs ? parseAttributes(rawAttrs) : {},
      rawAttrs,
      start: lt,
      openTagEnd: gt + 1,
      closeTagStart: selfClosing ? gt + 1 : -1,
      end: selfClosing ? gt + 1 : -1,
      selfClosing,
      children: [],
      directText: '',
    };

    if (stack.length > 0) {
      stack[stack.length - 1].children.push(elem);
    } else {
      if (root !== null) {
        return { root: null, error: `Multiple root elements found near <${name}> at offset ${lt}` };
      }
      root = elem;
    }

    if (!selfClosing) {
      stack.push(elem);
    }
    i = gt + 1;
  }

  if (stack.length > 0) {
    return {
      root: null,
      error: `Unclosed XML tag <${stack[stack.length - 1].name}> opened at offset ${stack[stack.length - 1].start}`,
    };
  }

  return { root };
}

export function validateXmlWellFormed(xml: string): { ok: boolean; error?: string } {
  const res = parseXml(xml);
  if (res.error) return { ok: false, error: res.error };
  if (!res.root) return { ok: false, error: 'XML document has no root element' };
  return { ok: true };
}

/**
 * Applies non-overlapping surgical character-range replacements to an XML string.
 * Throws if patches overlap so corruption is impossible by construction.
 */
export function applyXmlPatches(source: string, patches: XmlPatch[]): string {
  if (patches.length === 0) return source;
  const sorted = [...patches].sort((a, b) => a.start - b.start || a.end - b.end);

  for (let i = 0; i < sorted.length; i++) {
    const p = sorted[i];
    if (p.start < 0 || p.end < p.start || p.end > source.length) {
      throw new Error(`Invalid XML patch range [${p.start}, ${p.end}] for length ${source.length}`);
    }
    if (i > 0 && p.start < sorted[i - 1].end) {
      throw new Error(
        `Overlapping XML patches: [${sorted[i - 1].start}, ${sorted[i - 1].end}] and [${p.start}, ${p.end}]`,
      );
    }
  }

  let out = '';
  let cursor = 0;
  for (const p of sorted) {
    out += source.slice(cursor, p.start);
    out += p.replacement;
    cursor = p.end;
  }
  out += source.slice(cursor);
  return out;
}

export function findChild(el: XmlElement, name: string): XmlElement | undefined {
  return el.children.find((c) => c.name === name || c.localName === name);
}

export function findChildren(el: XmlElement, name: string): XmlElement[] {
  return el.children.filter((c) => c.name === name || c.localName === name);
}

export function collectDescendants(el: XmlElement, predicate: (node: XmlElement) => boolean): XmlElement[] {
  const out: XmlElement[] = [];
  const walk = (node: XmlElement) => {
    for (const child of node.children) {
      if (predicate(child)) out.push(child);
      walk(child);
    }
  };
  walk(el);
  return out;
}

export function getAttr(el: XmlElement | undefined, key: string): string | undefined {
  if (!el) return undefined;
  if (key in el.attrs) return el.attrs[key];
  const suffix = ':' + key;
  for (const [k, v] of Object.entries(el.attrs)) {
    if (k.endsWith(suffix)) return v;
  }
  return undefined;
}

export function needsXmlSpacePreserve(text: string): boolean {
  return text.length > 0 && (/^\s/.test(text) || /\s$/.test(text) || /  /.test(text));
}

export function buildTextTag(tagName: 'w:t' | 'w:delText', text: string): string {
  const escaped = escapeXmlText(text);
  const spaceAttr = needsXmlSpacePreserve(text) ? ' xml:space="preserve"' : '';
  return `<${tagName}${spaceAttr}>${escaped}</${tagName}>`;
}

import type { RunFormat } from '../types.js';
import {
  applyXmlPatches,
  buildTextTag,
  collectDescendants,
  escapeXmlAttr,
  findChild,
  findChildren,
  getAttr,
  parseXml,
  validateXmlWellFormed,
  type XmlElement,
  type XmlPatch,
} from '../xml/surgicalXml.js';

interface EditableTextSlot {
  /** The <w:t> element inside an editable run */
  tEl: XmlElement;
  /** The owning <w:r> element */
  rEl: XmlElement;
  /** Raw XML of owning <w:r>'s <w:rPr> (if any) */
  rPrXml: string;
  /** Start char index in paragraph plainText */
  charStart: number;
  /** End char index in paragraph plainText */
  charEnd: number;
  text: string;
}

export interface TargetLookupResult {
  partPath: string;
  element: XmlElement;
  xml: string;
}

/**
 * Resolves a stable target ID (e.g. "body:p:3", "body:t:0:r:1:c:2:p:0", "hdr:header1.xml:p:0")
 * directly to its exact XmlElement span inside the target XML string.
 */
export function resolveTargetElement(
  targetId: string,
  getXml: (partPath: string) => string | null,
): TargetLookupResult {
  // Header/Footer paragraph: hdr:<filename>:p:<idx> or ftr:<filename>:p:<idx>
  const hfMatch = /^(hdr|ftr):([^:]+):p:(\d+)$/.exec(targetId);
  if (hfMatch) {
    const partPath = `word/${hfMatch[2]}`;
    const pIdx = Number.parseInt(hfMatch[3], 10);
    const xml = getXml(partPath);
    if (!xml) throw new Error(`Part not found: ${partPath}`);
    const parsed = parseXml(xml);
    if (!parsed.root) throw new Error(`Cannot parse ${partPath}: ${parsed.error}`);
    const pEls = findChildren(parsed.root, 'w:p');
    const target = pEls[pIdx];
    if (!target) throw new Error(`Paragraph not found: ${targetId}`);
    return { partPath, element: target, xml };
  }

  const partPath = 'word/document.xml';
  const xml = getXml(partPath);
  if (!xml) throw new Error('Missing word/document.xml');
  const parsed = parseXml(xml);
  if (!parsed.root) throw new Error(`Cannot parse word/document.xml: ${parsed.error}`);
  const body = findChild(parsed.root, 'w:body');
  if (!body) throw new Error('Missing <w:body>');

  const bodyParagraphs: XmlElement[] = [];
  const bodyTables: XmlElement[] = [];

  const collectBody = (container: XmlElement) => {
    for (const child of container.children) {
      if (child.name === 'w:p') bodyParagraphs.push(child);
      else if (child.name === 'w:tbl') bodyTables.push(child);
      else if (child.name === 'w:sdt') {
        const content = findChild(child, 'w:sdtContent');
        if (content) collectBody(content);
      }
    }
  };
  collectBody(body);

  const pMatch = /^body:p:(\d+)$/.exec(targetId);
  if (pMatch) {
    const el = bodyParagraphs[Number.parseInt(pMatch[1], 10)];
    if (!el) throw new Error(`Paragraph not found: ${targetId}`);
    return { partPath, element: el, xml };
  }

  const tMatch = /^body:t:(\d+)$/.exec(targetId);
  if (tMatch) {
    const el = bodyTables[Number.parseInt(tMatch[1], 10)];
    if (!el) throw new Error(`Table not found: ${targetId}`);
    return { partPath, element: el, xml };
  }

  const cellPMatch = /^body:t:(\d+):r:(\d+):c:(\d+):p:(\d+)$/.exec(targetId);
  if (cellPMatch) {
    const tbl = bodyTables[Number.parseInt(cellPMatch[1], 10)];
    if (!tbl) throw new Error(`Table not found for ${targetId}`);
    const tr = findChildren(tbl, 'w:tr')[Number.parseInt(cellPMatch[2], 10)];
    if (!tr) throw new Error(`Row not found for ${targetId}`);
    const tc = findChildren(tr, 'w:tc')[Number.parseInt(cellPMatch[3], 10)];
    if (!tc) throw new Error(`Cell not found for ${targetId}`);
    const p = findChildren(tc, 'w:p')[Number.parseInt(cellPMatch[4], 10)];
    if (!p) throw new Error(`Cell paragraph not found for ${targetId}`);
    return { partPath, element: p, xml };
  }

  throw new Error(`Unsupported targetId: ${targetId}`);
}

/**
 * Collects all editable text slots (<w:t>) inside a <w:p> in visual order,
 * carefully skipping deleted text (<w:del>), equations (<m:oMath>), and
 * field instructions (<w:instrText>) so protected nodes are never corrupted.
 */
function collectEditableSlots(pEl: XmlElement, xml: string): { slots: EditableTextSlot[]; plainText: string } {
  const slots: EditableTextSlot[] = [];
  let plainText = '';

  const walk = (container: XmlElement) => {
    for (const child of container.children) {
      if (child.name === 'w:pPr' || child.name === 'w:del') continue;
      if (child.localName === 'oMath' || child.localName === 'oMathPara') continue;

      if (child.name === 'w:r') {
        const rPr = findChild(child, 'w:rPr');
        const rPrXml = rPr ? xml.slice(rPr.start, rPr.end) : '';
        for (const rChild of child.children) {
          if (rChild.name === 'w:t') {
            const text = rChild.directText;
            const charStart = plainText.length;
            plainText += text;
            slots.push({
              tEl: rChild,
              rEl: child,
              rPrXml,
              charStart,
              charEnd: plainText.length,
              text,
            });
          } else if (rChild.name === 'w:br' && getAttr(rChild, 'type') !== 'page') {
            plainText += '\n';
          } else if (rChild.name === 'w:tab') {
            plainText += '\t';
          }
        }
      } else if (
        child.name === 'w:hyperlink' ||
        child.name === 'w:ins' ||
        child.name === 'w:smartTag' ||
        child.name === 'w:fldSimple'
      ) {
        walk(child);
      } else if (child.name === 'w:sdt') {
        const content = findChild(child, 'w:sdtContent');
        if (content) walk(content);
      }
    }
  };

  walk(pEl);
  return { slots, plainText };
}

function findNextRevisionId(xml: string): number {
  let maxId = 0;
  const re = /<w:(?:ins|del)\b[^>]*\bw:id="(\d+)"/g;
  let m: RegExpExecArray | null;
  while ((m = re.exec(xml)) !== null) {
    const n = Number.parseInt(m[1], 10);
    if (n > maxId) maxId = n;
  }
  return maxId + 1;
}

function computeMinimalDiff(oldText: string, newText: string): {
  prefixLen: number;
  oldChangeEnd: number;
  removed: string;
  inserted: string;
} {
  let prefixLen = 0;
  const minLen = Math.min(oldText.length, newText.length);
  while (prefixLen < minLen && oldText[prefixLen] === newText[prefixLen]) {
    prefixLen++;
  }

  let suffixLen = 0;
  while (
    suffixLen < minLen - prefixLen &&
    oldText[oldText.length - 1 - suffixLen] === newText[newText.length - 1 - suffixLen]
  ) {
    suffixLen++;
  }

  const oldChangeEnd = oldText.length - suffixLen;
  const newChangeEnd = newText.length - suffixLen;

  return {
    prefixLen,
    oldChangeEnd,
    removed: oldText.slice(prefixLen, oldChangeEnd),
    inserted: newText.slice(prefixLen, newChangeEnd),
  };
}

function getParagraphDefaultRPrXml(pEl: XmlElement, xml: string): string {
  const pPr = findChild(pEl, 'w:pPr');
  const pPrRPr = pPr ? findChild(pPr, 'w:rPr') : undefined;
  if (pPrRPr) return xml.slice(pPrRPr.start, pPrRPr.end);
  const firstRun = findChild(pEl, 'w:r');
  const firstRPr = firstRun ? findChild(firstRun, 'w:rPr') : undefined;
  if (firstRPr) return xml.slice(firstRPr.start, firstRPr.end);
  return '';
}

function buildRunContentWithLineBreaks(text: string, tagName: 'w:t' | 'w:delText'): string {
  if (!text.includes('\n') && !text.includes('\t')) {
    return buildTextTag(tagName, text);
  }
  const parts: string[] = [];
  let buf = '';
  const flush = () => {
    if (buf.length > 0) {
      parts.push(buildTextTag(tagName, buf));
      buf = '';
    }
  };
  for (const ch of text) {
    if (ch === '\n') {
      flush();
      parts.push('<w:br/>');
    } else if (ch === '\t') {
      flush();
      parts.push('<w:tab/>');
    } else {
      buf += ch;
    }
  }
  flush();
  return parts.join('');
}

/**
 * Surgically edits a paragraph's text while preserving run-level formatting
 * (<w:rPr>), untouched runs, drawings, equations, comments, and bookmarks.
 * Optionally emits native Microsoft Word Track Changes (<w:del> / <w:ins>).
 */
export function patchParagraphText(
  xml: string,
  pEl: XmlElement,
  newText: string,
  options: { trackChanges?: boolean; author?: string; dateIso?: string } = {},
): { xml: string; before: string; after: string; changed: boolean } {
  const { slots, plainText: oldText } = collectEditableSlots(pEl, xml);
  if (oldText === newText) {
    return { xml, before: oldText, after: newText, changed: false };
  }

  const author = escapeXmlAttr(options.author || 'IntactOffice User');
  const dateIso = escapeXmlAttr(options.dateIso || new Date().toISOString().replace(/\.\d{3}Z$/, 'Z'));

  // Case 1: Paragraph has no editable <w:t> runs yet (e.g., empty paragraph)
  if (slots.length === 0) {
    const rPrXml = getParagraphDefaultRPrXml(pEl, xml);
    let innerRun = `<w:r>${rPrXml}${buildRunContentWithLineBreaks(newText, 'w:t')}</w:r>`;
    if (options.trackChanges && newText.length > 0) {
      const revId = findNextRevisionId(xml);
      innerRun = `<w:ins w:id="${revId}" w:author="${author}" w:date="${dateIso}">${innerRun}</w:ins>`;
    }

    const patch: XmlPatch = pEl.selfClosing
      ? {
          start: pEl.start,
          end: pEl.end,
          replacement: `<${pEl.name}${pEl.rawAttrs}>${innerRun}</${pEl.name}>`,
        }
      : {
          start: pEl.closeTagStart,
          end: pEl.closeTagStart,
          replacement: innerRun,
        };

    const nextXml = applyXmlPatches(xml, [patch]);
    assertValidXml(nextXml);
    return { xml: nextXml, before: oldText, after: newText, changed: true };
  }

  const diff = computeMinimalDiff(oldText, newText);
  const { prefixLen, oldChangeEnd, removed, inserted } = diff;

  // Find which editable slots intersect the changed range [prefixLen, oldChangeEnd)
  const affectedIndices: number[] = [];
  for (let i = 0; i < slots.length; i++) {
    const s = slots[i];
    if (removed.length === 0) {
      // Pure insertion: pick the slot containing prefixLen (prefer end of preceding slot)
      if (prefixLen >= s.charStart && prefixLen <= s.charEnd) {
        affectedIndices.push(i);
        break;
      }
    } else {
      if (s.charEnd > prefixLen && s.charStart < oldChangeEnd) {
        affectedIndices.push(i);
      }
    }
  }

  if (affectedIndices.length === 0) {
    // Fallback to last slot (e.g., edit at very end after a trailing <w:br/>)
    affectedIndices.push(slots.length - 1);
  }

  const patches: XmlPatch[] = [];

  if (!options.trackChanges) {
    // Normal surgical mode: mutate ONLY the touched <w:t> tags!
    // Every untouched run, every <w:rPr>, every drawing/math/comment stays verbatim.
    for (let k = 0; k < affectedIndices.length; k++) {
      const idx = affectedIndices[k];
      const slot = slots[idx];
      const localDelStart = Math.max(0, Math.min(slot.text.length, prefixLen - slot.charStart));
      const localDelEnd = Math.max(localDelStart, Math.min(slot.text.length, oldChangeEnd - slot.charStart));

      const keptPrefix = slot.text.slice(0, localDelStart);
      const keptSuffix = slot.text.slice(localDelEnd);
      const replacementText = k === 0 ? keptPrefix + inserted + keptSuffix : keptPrefix + keptSuffix;

      patches.push({
        start: slot.tEl.start,
        end: slot.tEl.end,
        replacement: buildRunContentWithLineBreaks(replacementText, 'w:t'),
      });
    }
  } else {
    // Native Word Track Changes mode:
    // Emit genuine <w:del> and <w:ins> elements preserving the exact <w:rPr> of affected runs!
    // Only wrap direct child <w:r> elements cleanly; if a slot's <w:r> also holds non-text
    // nodes (like <w:drawing>), keep that <w:r> untouched and insert siblings around it safely.
    let nextRevId = findNextRevisionId(xml);

    // Group affected slots by their parent <w:r> to prevent overlapping patches on the same <w:r>
    const processedRuns = new Set<XmlElement>();
    let insertedEmitted = false;

    for (let k = 0; k < affectedIndices.length; k++) {
      const slot = slots[affectedIndices[k]];
      const rEl = slot.rEl;
      const runHasOtherNonTextChildren = rEl.children.some(
        (c) => c.name !== 'w:rPr' && c.name !== 'w:t',
      );
      const runIsDirectChildOfP = pEl.children.includes(rEl);

      const localDelStart = Math.max(0, Math.min(slot.text.length, prefixLen - slot.charStart));
      const localDelEnd = Math.max(localDelStart, Math.min(slot.text.length, oldChangeEnd - slot.charStart));
      const keptPrefix = slot.text.slice(0, localDelStart);
      const removedSlice = slot.text.slice(localDelStart, localDelEnd);
      const keptSuffix = slot.text.slice(localDelEnd);

      if (runIsDirectChildOfP && !runHasOtherNonTextChildren && !processedRuns.has(rEl)) {
        processedRuns.add(rEl);
        const pieces: string[] = [];

        if (keptPrefix.length > 0) {
          pieces.push(`<w:r>${slot.rPrXml}${buildRunContentWithLineBreaks(keptPrefix, 'w:t')}</w:r>`);
        }
        if (removedSlice.length > 0) {
          const delId = nextRevId++;
          pieces.push(
            `<w:del w:id="${delId}" w:author="${author}" w:date="${dateIso}"><w:r>${slot.rPrXml}${buildRunContentWithLineBreaks(removedSlice, 'w:delText')}</w:r></w:del>`,
          );
        }
        if (!insertedEmitted && inserted.length > 0) {
          insertedEmitted = true;
          const insId = nextRevId++;
          pieces.push(
            `<w:ins w:id="${insId}" w:author="${author}" w:date="${dateIso}"><w:r>${slot.rPrXml}${buildRunContentWithLineBreaks(inserted, 'w:t')}</w:r></w:ins>`,
          );
        }
        if (keptSuffix.length > 0) {
          pieces.push(`<w:r>${slot.rPrXml}${buildRunContentWithLineBreaks(keptSuffix, 'w:t')}</w:r>`);
        }

        patches.push({
          start: rEl.start,
          end: rEl.end,
          replacement: pieces.join(''),
        });
      } else {
        // Safe fallback for runs inside hyperlinks/existing <w:ins> or runs with drawings:
        // update <w:t> cleanly without breaking parent wrapper schema.
        const replacementText =
          !insertedEmitted ? keptPrefix + inserted + keptSuffix : keptPrefix + keptSuffix;
        if (!insertedEmitted) insertedEmitted = true;
        patches.push({
          start: slot.tEl.start,
          end: slot.tEl.end,
          replacement: buildRunContentWithLineBreaks(replacementText, 'w:t'),
        });
      }
    }
  }

  const nextXml = applyXmlPatches(xml, patches);
  assertValidXml(nextXml);
  return { xml: nextXml, before: oldText, after: newText, changed: true };
}

export type ParagraphFormatPatch = Partial<
  Pick<
    RunFormat,
    'bold' | 'italic' | 'underline' | 'strike' | 'color' | 'highlight' | 'fontSizePt' | 'fontFamily'
  >
>;

export interface ParagraphLayoutPatch {
  align?: 'left' | 'center' | 'right' | 'justify';
  lineHeight?: number;
  indentFirstLinePt?: number;
  headingLevel?: 0 | 1 | 2 | 3;
}

/**
 * Surgically updates inline formatting (<w:b>, <w:i>, <w:u>, <w:strike>,
 * <w:color>, <w:highlight>, <w:sz>, <w:rFonts>) on either a selected character
 * range [start, end) or all editable runs in a paragraph, keeping all other
 * <w:rPr> children and protected nodes verbatim.
 */
export function patchParagraphFormat(
  xml: string,
  pEl: XmlElement,
  format: ParagraphFormatPatch,
  range?: { start: number; end: number },
): { xml: string; changed: boolean } {
  // Range-scoped formatting: surgically split only the touched direct <w:r> runs
  if (range && range.end > range.start) {
    const { slots } = collectEditableSlots(pEl, xml);
    if (slots.length === 0) return { xml, changed: false };

    const patches: XmlPatch[] = [];
    const processedRuns = new Set<XmlElement>();

    for (const slot of slots) {
      if (slot.charEnd <= range.start || slot.charStart >= range.end) continue;
      const rEl = slot.rEl;
      const runIsDirect = pEl.children.includes(rEl);
      const runHasNonText = rEl.children.some((c) => c.name !== 'w:rPr' && c.name !== 'w:t');

      if (runIsDirect && !runHasNonText && !processedRuns.has(rEl)) {
        processedRuns.add(rEl);
        const localStart = Math.max(0, range.start - slot.charStart);
        const localEnd = Math.min(slot.text.length, range.end - slot.charStart);
        const before = slot.text.slice(0, localStart);
        const middle = slot.text.slice(localStart, localEnd);
        const after = slot.text.slice(localEnd);

        const nextRPr = updateRPrXml(slot.rPrXml || '<w:rPr></w:rPr>', format);
        const pieces: string[] = [];
        if (before) pieces.push(`<w:r>${slot.rPrXml}${buildRunContentWithLineBreaks(before, 'w:t')}</w:r>`);
        if (middle) pieces.push(`<w:r>${nextRPr}${buildRunContentWithLineBreaks(middle, 'w:t')}</w:r>`);
        if (after) pieces.push(`<w:r>${slot.rPrXml}${buildRunContentWithLineBreaks(after, 'w:t')}</w:r>`);

        patches.push({ start: rEl.start, end: rEl.end, replacement: pieces.join('') });
      } else if (!processedRuns.has(rEl)) {
        processedRuns.add(rEl);
        const rPr = findChild(rEl, 'w:rPr');
        if (rPr) {
          patches.push({
            start: rPr.start,
            end: rPr.end,
            replacement: updateRPrXml(xml.slice(rPr.start, rPr.end), format),
          });
        } else {
          patches.push({
            start: rEl.openTagEnd,
            end: rEl.openTagEnd,
            replacement: updateRPrXml('<w:rPr></w:rPr>', format),
          });
        }
      }
    }

    if (patches.length === 0) return { xml, changed: false };
    const nextXml = applyXmlPatches(xml, patches);
    assertValidXml(nextXml);
    return { xml: nextXml, changed: true };
  }

  // Whole-paragraph formatting: update every editable <w:r> + <w:pPr><w:rPr>
  const runs = collectDescendants(pEl, (c) => c.name === 'w:r' && Boolean(findChild(c, 'w:t')));
  if (runs.length === 0) return { xml, changed: false };

  const patches: XmlPatch[] = [];

  for (const run of runs) {
    const rPr = findChild(run, 'w:rPr');
    if (rPr) {
      const updatedRPr = updateRPrXml(xml.slice(rPr.start, rPr.end), format);
      patches.push({ start: rPr.start, end: rPr.end, replacement: updatedRPr });
    } else {
      const createdRPr = updateRPrXml('<w:rPr></w:rPr>', format);
      patches.push({ start: run.openTagEnd, end: run.openTagEnd, replacement: createdRPr });
    }
  }

  const nextXml = applyXmlPatches(xml, patches);
  assertValidXml(nextXml);
  return { xml: nextXml, changed: true };
}

/**
 * Surgically updates paragraph-level layout (<w:jc>, <w:spacing w:line>,
 * <w:ind w:firstLine>, <w:pStyle>/<w:outlineLvl>) inside <w:pPr> while keeping
 * every other <w:pPr> child (<w:sectPr>, <w:numPr>, borders, etc.) intact.
 */
export function patchParagraphLayout(
  xml: string,
  pEl: XmlElement,
  layout: ParagraphLayoutPatch,
): { xml: string; changed: boolean } {
  const existingPPr = findChild(pEl, 'w:pPr');
  const rawPPr = existingPPr ? xml.slice(existingPPr.start, existingPPr.end) : '<w:pPr></w:pPr>';
  const parsed = parseXml(rawPPr);
  if (!parsed.root) return { xml, changed: false };
  const root = parsed.root;
  const patches: XmlPatch[] = [];
  const toPrepend: string[] = [];
  const toAppend: string[] = [];

  const upsertTag = (tagName: string, tagXml: string | null, prepend = false) => {
    const found = findChild(root, tagName);
    if (found) {
      patches.push({ start: found.start, end: found.end, replacement: tagXml ?? '' });
    } else if (tagXml) {
      if (prepend) toPrepend.push(tagXml);
      else toAppend.push(tagXml);
    }
  };

  if (layout.headingLevel !== undefined) {
    if (layout.headingLevel === 0) {
      upsertTag('w:pStyle', '<w:pStyle w:val="Normal"/>', true);
      upsertTag('w:outlineLvl', null);
    } else {
      upsertTag('w:pStyle', `<w:pStyle w:val="Heading${layout.headingLevel}"/>`, true);
      upsertTag('w:outlineLvl', `<w:outlineLvl w:val="${layout.headingLevel - 1}"/>`);
    }
  }

  if (layout.align !== undefined) {
    const val = layout.align === 'justify' ? 'both' : layout.align;
    upsertTag('w:jc', `<w:jc w:val="${val}"/>`);
  }

  if (layout.lineHeight !== undefined) {
    const lineTwips = Math.round(layout.lineHeight * 240);
    const existingSpacing = findChild(root, 'w:spacing');
    if (existingSpacing) {
      const attrs = { ...existingSpacing.attrs, 'w:line': String(lineTwips), 'w:lineRule': 'auto' };
      const attrStr = Object.entries(attrs)
        .map(([k, v]) => `${k}="${escapeXmlAttr(v)}"`)
        .join(' ');
      patches.push({
        start: existingSpacing.start,
        end: existingSpacing.end,
        replacement: `<w:spacing ${attrStr}/>`,
      });
    } else {
      toAppend.push(`<w:spacing w:line="${lineTwips}" w:lineRule="auto"/>`);
    }
  }

  if (layout.indentFirstLinePt !== undefined) {
    const twips = Math.max(0, Math.round(layout.indentFirstLinePt * 20));
    const existingInd = findChild(root, 'w:ind');
    if (existingInd) {
      const attrs = { ...existingInd.attrs };
      delete attrs['w:firstLineChars'];
      if (twips > 0) attrs['w:firstLine'] = String(twips);
      else delete attrs['w:firstLine'];
      const entries = Object.entries(attrs);
      const rep =
        entries.length > 0
          ? `<w:ind ${entries.map(([k, v]) => `${k}="${escapeXmlAttr(v)}"`).join(' ')}/>`
          : '';
      patches.push({ start: existingInd.start, end: existingInd.end, replacement: rep });
    } else if (twips > 0) {
      toAppend.push(`<w:ind w:firstLine="${twips}"/>`);
    }
  }

  let updatedPPr: string;
  if (root.selfClosing) {
    updatedPPr = `<w:pPr>${toPrepend.join('')}${toAppend.join('')}</w:pPr>`;
  } else {
    if (toPrepend.length > 0) {
      patches.push({ start: root.openTagEnd, end: root.openTagEnd, replacement: toPrepend.join('') });
    }
    if (toAppend.length > 0) {
      // Insert before <w:sectPr> or <w:rPr> inside <w:pPr> to keep OOXML schema element order valid!
      const anchor = findChild(root, 'w:rPr') ?? findChild(root, 'w:sectPr');
      const insertAt = anchor ? anchor.start : root.closeTagStart;
      patches.push({ start: insertAt, end: insertAt, replacement: toAppend.join('') });
    }
    updatedPPr = applyXmlPatches(rawPPr, patches);
  }

  let nextXml: string;
  if (existingPPr) {
    nextXml = applyXmlPatches(xml, [{ start: existingPPr.start, end: existingPPr.end, replacement: updatedPPr }]);
  } else if (pEl.selfClosing) {
    nextXml = applyXmlPatches(xml, [
      { start: pEl.start, end: pEl.end, replacement: `<${pEl.name}${pEl.rawAttrs}>${updatedPPr}</${pEl.name}>` },
    ]);
  } else {
    nextXml = applyXmlPatches(xml, [
      { start: pEl.openTagEnd, end: pEl.openTagEnd, replacement: updatedPPr },
    ]);
  }

  assertValidXml(nextXml);
  return { xml: nextXml, changed: true };
}

function mapHighlightToWordName(val: string): string {
  const clean = val.toLowerCase();
  if (clean === 'none' || clean === 'transparent' || clean === '') return 'none';
  const hexMap: Record<string, string> = {
    '#fef08a': 'yellow',
    '#bbf7d0': 'green',
    '#a5f3fc': 'cyan',
    '#bfdbfe': 'blue',
    '#fecaca': 'red',
    '#f5d0fe': 'magenta',
    '#e5e7eb': 'lightGray',
  };
  return hexMap[clean] ?? val;
}

function updateRPrXml(rPrXml: string, format: ParagraphFormatPatch): string {
  const parsed = parseXml(rPrXml);
  if (!parsed.root) return rPrXml;
  const root = parsed.root;
  const patches: XmlPatch[] = [];
  const toAppend: string[] = [];

  const handleToggle = (tagName: string, value: boolean | undefined, onXml: string, offXml: string) => {
    if (value === undefined) return;
    const existing = findChild(root, tagName);
    if (existing) {
      patches.push({ start: existing.start, end: existing.end, replacement: value ? onXml : offXml });
    } else {
      toAppend.push(value ? onXml : offXml);
    }
  };

  handleToggle('w:b', format.bold, '<w:b/>', '<w:b w:val="0"/>');
  handleToggle('w:i', format.italic, '<w:i/>', '<w:i w:val="0"/>');
  handleToggle('w:u', format.underline, '<w:u w:val="single"/>', '<w:u w:val="none"/>');
  handleToggle('w:strike', format.strike, '<w:strike/>', '<w:strike w:val="0"/>');

  if (format.color !== undefined) {
    const cleanHex = format.color.replace(/^#/, '').toUpperCase();
    const colorTag =
      cleanHex === 'AUTO' || cleanHex === ''
        ? '<w:color w:val="auto"/>'
        : `<w:color w:val="${escapeXmlAttr(cleanHex)}"/>`;
    const existing = findChild(root, 'w:color');
    if (existing) {
      patches.push({ start: existing.start, end: existing.end, replacement: colorTag });
    } else {
      toAppend.push(colorTag);
    }
  }

  if (format.highlight !== undefined) {
    const wordColor = mapHighlightToWordName(format.highlight);
    const hlTag = wordColor === 'none' ? '' : `<w:highlight w:val="${escapeXmlAttr(wordColor)}"/>`;
    const existing = findChild(root, 'w:highlight');
    if (existing) {
      patches.push({ start: existing.start, end: existing.end, replacement: hlTag });
    } else if (hlTag) {
      toAppend.push(hlTag);
    }
  }

  if (format.fontSizePt !== undefined && format.fontSizePt > 0) {
    const halfPts = Math.round(format.fontSizePt * 2);
    for (const szTagName of ['w:sz', 'w:szCs']) {
      const szTag = `<${szTagName} w:val="${halfPts}"/>`;
      const existing = findChild(root, szTagName);
      if (existing) {
        patches.push({ start: existing.start, end: existing.end, replacement: szTag });
      } else {
        toAppend.push(szTag);
      }
    }
  }

  if (format.fontFamily !== undefined && format.fontFamily.trim()) {
    const fn = escapeXmlAttr(format.fontFamily.trim());
    const fontTag = `<w:rFonts w:ascii="${fn}" w:eastAsia="${fn}" w:hAnsi="${fn}"/>`;
    const existing = findChild(root, 'w:rFonts');
    if (existing) {
      patches.push({ start: existing.start, end: existing.end, replacement: fontTag });
    } else {
      toAppend.push(fontTag);
    }
  }

  if (toAppend.length > 0) {
    if (root.selfClosing) {
      return `<w:rPr>${toAppend.join('')}</w:rPr>`;
    }
    patches.push({ start: root.closeTagStart, end: root.closeTagStart, replacement: toAppend.join('') });
  }

  return applyXmlPatches(rPrXml, patches);
}

/**
 * Inserts a new paragraph right after `refParagraph`, cloning its <w:pPr>
 * (with any <w:sectPr> safely stripped!) and default <w:rPr> so fonts, line
 * spacing, and indents match seamlessly.
 */
export function patchInsertParagraphAfter(
  xml: string,
  refParagraph: XmlElement,
  text: string,
): { xml: string } {
  const pPr = findChild(refParagraph, 'w:pPr');
  let pPrXml = '';
  if (pPr) {
    const rawPPr = xml.slice(pPr.start, pPr.end);
    const parsedPPr = parseXml(rawPPr);
    if (parsedPPr.root) {
      const sect = findChild(parsedPPr.root, 'w:sectPr');
      const pb = findChild(parsedPPr.root, 'w:pageBreakBefore');
      const stripPatches: XmlPatch[] = [];
      if (sect) stripPatches.push({ start: sect.start, end: sect.end, replacement: '' });
      if (pb) stripPatches.push({ start: pb.start, end: pb.end, replacement: '' });
      pPrXml = applyXmlPatches(rawPPr, stripPatches);
    }
  }

  const rPrXml = getParagraphDefaultRPrXml(refParagraph, xml);
  const runXml = text.length > 0 ? `<w:r>${rPrXml}${buildRunContentWithLineBreaks(text, 'w:t')}</w:r>` : '';
  const newPXml = `<w:p>${pPrXml}${runXml}</w:p>`;

  const nextXml = applyXmlPatches(xml, [
    { start: refParagraph.end, end: refParagraph.end, replacement: newPXml },
  ]);
  assertValidXml(nextXml);
  return { xml: nextXml };
}

/**
 * Safely deletes a paragraph. If the paragraph carries a <w:sectPr> section
 * boundary, preserves the paragraph shell with <w:pPr> intact and clears only
 * its text runs so page layout is never corrupted.
 */
export function patchDeleteParagraph(
  xml: string,
  pEl: XmlElement,
): { xml: string; clearedOnly: boolean } {
  const pPr = findChild(pEl, 'w:pPr');
  const hasSectPr = Boolean(pPr && findChild(pPr, 'w:sectPr'));

  if (hasSectPr) {
    const pPrXml = pPr ? xml.slice(pPr.start, pPr.end) : '';
    const nextXml = applyXmlPatches(xml, [
      { start: pEl.start, end: pEl.end, replacement: `<w:p>${pPrXml}</w:p>` },
    ]);
    assertValidXml(nextXml);
    return { xml: nextXml, clearedOnly: true };
  }

  const nextXml = applyXmlPatches(xml, [{ start: pEl.start, end: pEl.end, replacement: '' }]);
  assertValidXml(nextXml);
  return { xml: nextXml, clearedOnly: false };
}

/**
 * Clones a table row verbatim (keeping every column's <w:tcPr> widths, borders,
 * shading, and run styling) and populates each cell with `cellTexts` (or empty).
 */
export function patchCloneTableRow(
  xml: string,
  tblEl: XmlElement,
  afterRowIndex: number,
  cellTexts?: string[],
): { xml: string } {
  const rows = findChildren(tblEl, 'w:tr');
  const sourceRow = rows[afterRowIndex];
  if (!sourceRow) throw new Error(`Row index ${afterRowIndex} out of bounds`);

  let clonedRowXml = xml.slice(sourceRow.start, sourceRow.end);
  const parsedRow = parseXml(clonedRowXml);
  if (!parsedRow.root) throw new Error('Failed to parse cloned table row XML');

  const rowPatches: XmlPatch[] = [];

  // Strip tblHeader from cloned data row if source row was a header row
  const trPr = findChild(parsedRow.root, 'w:trPr');
  if (trPr) {
    const tblHeader = findChild(trPr, 'w:tblHeader');
    if (tblHeader) {
      rowPatches.push({ start: tblHeader.start, end: tblHeader.end, replacement: '' });
    }
  }

  const cells = findChildren(parsedRow.root, 'w:tc');
  for (let cIdx = 0; cIdx < cells.length; cIdx++) {
    const tc = cells[cIdx];
    const desiredText = cellTexts?.[cIdx] ?? '';

    // Clear vMerge on cloned cell so it starts cleanly as a normal cell
    const tcPr = findChild(tc, 'w:tcPr');
    if (tcPr) {
      const vMerge = findChild(tcPr, 'w:vMerge');
      if (vMerge) rowPatches.push({ start: vMerge.start, end: vMerge.end, replacement: '' });
    }

    const pEls = findChildren(tc, 'w:p');
    for (let pIdx = 0; pIdx < pEls.length; pIdx++) {
      const p = pEls[pIdx];
      if (pIdx > 0) {
        // Keep only first paragraph in cloned row cell
        rowPatches.push({ start: p.start, end: p.end, replacement: '' });
        continue;
      }

      const pPr = findChild(p, 'w:pPr');
      const pPrXml = pPr ? clonedRowXml.slice(pPr.start, pPr.end) : '';
      const firstRun = collectDescendants(p, (n) => n.name === 'w:r')[0];
      const rPr = firstRun ? findChild(firstRun, 'w:rPr') : undefined;
      const rPrXml = rPr ? clonedRowXml.slice(rPr.start, rPr.end) : '';
      const runXml = desiredText
        ? `<w:r>${rPrXml}${buildRunContentWithLineBreaks(desiredText, 'w:t')}</w:r>`
        : '';

      rowPatches.push({
        start: p.start,
        end: p.end,
        replacement: `<w:p>${pPrXml}${runXml}</w:p>`,
      });
    }
  }

  clonedRowXml = applyXmlPatches(clonedRowXml, rowPatches);
  assertValidXml(clonedRowXml);

  const nextXml = applyXmlPatches(xml, [
    { start: sourceRow.end, end: sourceRow.end, replacement: clonedRowXml },
  ]);
  assertValidXml(nextXml);
  return { xml: nextXml };
}

/**
 * Safely deletes a table row (refuses to delete the last remaining row or rows
 * participating in vertical merges to avoid corrupting table grids).
 */
export function patchDeleteTableRow(
  xml: string,
  tblEl: XmlElement,
  rowIndex: number,
): { xml: string } {
  const rows = findChildren(tblEl, 'w:tr');
  if (rows.length <= 1) {
    throw new Error('Cannot delete the only remaining row in a table');
  }
  const target = rows[rowIndex];
  if (!target) throw new Error(`Row index ${rowIndex} out of bounds`);

  const hasVMerge = collectDescendants(target, (n) => n.name === 'w:vMerge').length > 0;
  if (hasVMerge) {
    throw new Error('该行包含纵向合并单元格 (vMerge)，为保护表格结构已禁止直接删除整行');
  }

  const nextXml = applyXmlPatches(xml, [{ start: target.start, end: target.end, replacement: '' }]);
  assertValidXml(nextXml);
  return { xml: nextXml };
}

function assertValidXml(xml: string): void {
  const check = validateXmlWellFormed(xml);
  if (!check.ok) {
    throw new Error(`Surgical XML integrity check failed: ${check.error}`);
  }
}

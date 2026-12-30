import type { ImageWrapMode, PageSetup, RichPasteParagraph, RichPasteRun, RunFormat } from '../types.js';
import { parsePageSetup } from './styles.js';
import {
  applyXmlPatches,
  buildTextTag,
  collectDescendants,
  escapeXmlAttr,
  escapeXmlText,
  needsXmlSpacePreserve,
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
  /** Only an immediately adjacent paragraph under the same XML parent. */
  previousParagraph?: XmlElement;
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

  // Paragraph IDs skip tables and flatten content controls. Check the original
  // siblings before filtering elements, including inside table cells.
  const paragraphTarget = (parent: XmlElement, element: XmlElement): TargetLookupResult => {
    const previous = parent.children[parent.children.indexOf(element) - 1];
    return {
      partPath, element, xml,
      previousParagraph: previous?.name === 'w:p' ? previous : undefined,
    };
  };

  const pMatch = /^body:p:(\d+)$/.exec(targetId);
  const requestedIndex = pMatch ? Number(pMatch[1]) : -1;
  let paragraphIndex = 0;
  const bodyTables: XmlElement[] = [];

  const collectBody = (container: XmlElement): TargetLookupResult | undefined => {
    for (const child of container.children) {
      if (child.name === 'w:p') {
        if (paragraphIndex === requestedIndex) return paragraphTarget(container, child);
        paragraphIndex++;
      } else if (child.name === 'w:tbl') {
        bodyTables.push(child);
      } else if (child.name === 'w:sdt') {
        const content = findChild(child, 'w:sdtContent');
        const match = content && collectBody(content);
        if (match) return match;
      }
    }
  };
  const targetParagraph = collectBody(body);

  if (pMatch) {
    if (!targetParagraph) throw new Error(`Paragraph not found: ${targetId}`);
    return targetParagraph;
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
    return paragraphTarget(tc, p);
  }

  throw new Error(`Unsupported targetId: ${targetId}`);
}

/**
 * Collects all editable text slots (<w:t>) inside a <w:p> in visual order,
 * carefully skipping deleted text (<w:del>), equations (<m:oMath>), and
 * field instructions (<w:instrText>) so protected nodes are never corrupted.
 */
function collectEditableSlots(
  pEl: XmlElement,
  xml: string,
  // Only a paragraph split needs the visible text range of each enclosing element.
  ranges?: Map<XmlElement, { start: number; end: number }>,
): { slots: EditableTextSlot[]; plainText: string } {
  const slots: EditableTextSlot[] = [];
  let plainText = '';

  const walk = (container: XmlElement) => {
    for (const child of container.children) {
      if (child.name === 'w:pPr' || child.name === 'w:del') continue;
      if (child.localName === 'oMath' || child.localName === 'oMathPara') continue;

      const start = plainText.length;
      if (child.name === 'w:r') {
        const rPr = findChild(child, 'w:rPr');
        const rPrXml = rPr ? xml.slice(rPr.start, rPr.end) : '';
        for (const rChild of child.children) {
          const charStart = plainText.length;
          if (rChild.name === 'w:t') {
            const text = rChild.directText;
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
          if (plainText.length > charStart) ranges?.set(rChild, { start: charStart, end: plainText.length });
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
      if (plainText.length > start) ranges?.set(child, { start, end: plainText.length });
    }
  };

  walk(pEl);
  return { slots, plainText };
}

function findNextRevisionId(xml: string): number {
  let maxId = 0;
  const re = /<w:(?:ins|del)\b[^>]*\bw:id\s*=\s*["'](\d+)["']/g;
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
    | 'bold'
    | 'italic'
    | 'underline'
    | 'strike'
    | 'color'
    | 'highlight'
    | 'fontSizePt'
    | 'fontFamily'
    | 'superscript'
    | 'subscript'
  >
> & { clearFormatting?: boolean };

export interface ParagraphLayoutPatch {
  align?: 'left' | 'center' | 'right' | 'justify';
  lineHeight?: number;
  indentFirstLinePt?: number;
  indentLeftPt?: number;
  indentRightPt?: number;
  spaceBeforePt?: number;
  spaceAfterPt?: number;
  headingLevel?: 0 | 1 | 2 | 3 | 4;
  listNumId?: string | null;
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
  const buildPPrRPrPatch = (createIfMissing: boolean): XmlPatch | null => {
    const pPr = findChild(pEl, 'w:pPr');
    if (pPr) {
      const pPrRPr = findChild(pPr, 'w:rPr');
      if (pPrRPr) {
        const raw = xml.slice(pPrRPr.start, pPrRPr.end);
        const updated = updateRPrXml(raw, format);
        return updated !== raw ? { start: pPrRPr.start, end: pPrRPr.end, replacement: updated } : null;
      }
      if (!createIfMissing) return null;
      const created = updateRPrXml('<w:rPr></w:rPr>', format);
      if (pPr.selfClosing) {
        return { start: pPr.start, end: pPr.end, replacement: `<w:pPr>${created}</w:pPr>` };
      }
      const sectAnchor = findChild(pPr, 'w:sectPr');
      const insertAt = sectAnchor ? sectAnchor.start : pPr.closeTagStart;
      return { start: insertAt, end: insertAt, replacement: created };
    }
    if (!createIfMissing) return null;
    const created = `<w:pPr>${updateRPrXml('<w:rPr></w:rPr>', format)}</w:pPr>`;
    if (pEl.selfClosing) {
      return {
        start: pEl.start,
        end: pEl.end,
        replacement: `<${pEl.name}${pEl.rawAttrs}>${created}</${pEl.name}>`,
      };
    }
    return { start: pEl.openTagEnd, end: pEl.openTagEnd, replacement: created };
  };

  // Range-scoped formatting: surgically split only the touched direct <w:r> runs
  if (range && range.end > range.start) {
    const { slots, plainText } = collectEditableSlots(pEl, xml);
    if (slots.length === 0) return { xml, changed: false };

    const patches: XmlPatch[] = [];
    const processedRuns = new Set<XmlElement>();

    // When the selection covers the whole paragraph, also sync <w:pPr><w:rPr> like Word
    // so stale paragraph-mark formatting (e.g. underline) doesn't linger on future edits.
    if (range.start <= 0 && range.end >= plainText.length) {
      const pPrPatch = buildPPrRPrPatch(false);
      if (pPrPatch) patches.push(pPrPatch);
    }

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

  // Whole-paragraph formatting: update every editable <w:r> AND <w:pPr><w:rPr>
  // (including empty paragraphs so formatting before typing matches Word).
  const runs = collectDescendants(pEl, (c) => c.name === 'w:r' && Boolean(findChild(c, 'w:t')));
  const patches: XmlPatch[] = [];

  const pPrPatch = buildPPrRPrPatch(runs.length === 0);
  if (pPrPatch) patches.push(pPrPatch);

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

  if (patches.length === 0) return { xml, changed: false };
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

  if (layout.lineHeight !== undefined || layout.spaceBeforePt !== undefined || layout.spaceAfterPt !== undefined) {
    const existingSpacing = findChild(root, 'w:spacing');
    const attrs: Record<string, string> = existingSpacing ? { ...existingSpacing.attrs } : {};
    if (layout.lineHeight !== undefined) {
      attrs['w:line'] = String(Math.round(layout.lineHeight * 240));
      attrs['w:lineRule'] = 'auto';
    }
    if (layout.spaceBeforePt !== undefined) {
      attrs['w:before'] = String(Math.max(0, Math.round(layout.spaceBeforePt * 20)));
    }
    if (layout.spaceAfterPt !== undefined) {
      attrs['w:after'] = String(Math.max(0, Math.round(layout.spaceAfterPt * 20)));
    }
    const attrStr = Object.entries(attrs)
      .map(([k, v]) => `${k}="${escapeXmlAttr(v)}"`)
      .join(' ');
    const spacingXml = `<w:spacing ${attrStr}/>`;
    if (existingSpacing) {
      patches.push({ start: existingSpacing.start, end: existingSpacing.end, replacement: spacingXml });
    } else {
      toAppend.push(spacingXml);
    }
  }

  if (
    layout.indentFirstLinePt !== undefined ||
    layout.indentLeftPt !== undefined ||
    layout.indentRightPt !== undefined
  ) {
    const existingInd = findChild(root, 'w:ind');
    const attrs: Record<string, string> = existingInd ? { ...existingInd.attrs } : {};
    if (layout.indentFirstLinePt !== undefined) {
      delete attrs['w:firstLineChars'];
      delete attrs['w:hanging'];
      delete attrs['w:hangingChars'];
      const twips = Math.max(0, Math.round(layout.indentFirstLinePt * 20));
      if (twips > 0) attrs['w:firstLine'] = String(twips);
      else delete attrs['w:firstLine'];
    }
    if (layout.indentLeftPt !== undefined) {
      delete attrs['w:leftChars'];
      delete attrs['w:start'];
      const twips = Math.max(0, Math.round(layout.indentLeftPt * 20));
      if (twips > 0) attrs['w:left'] = String(twips);
      else delete attrs['w:left'];
    }
    if (layout.indentRightPt !== undefined) {
      delete attrs['w:rightChars'];
      delete attrs['w:end'];
      const twips = Math.max(0, Math.round(layout.indentRightPt * 20));
      if (twips > 0) attrs['w:right'] = String(twips);
      else delete attrs['w:right'];
    }
    const entries = Object.entries(attrs);
    const rep =
      entries.length > 0
        ? `<w:ind ${entries.map(([k, v]) => `${k}="${escapeXmlAttr(v)}"`).join(' ')}/>`
        : '';
    if (existingInd) {
      patches.push({ start: existingInd.start, end: existingInd.end, replacement: rep });
    } else if (rep) {
      toAppend.push(rep);
    }
  }

  if (layout.listNumId !== undefined) {
    if (layout.listNumId === null) {
      upsertTag('w:numPr', null);
    } else {
      upsertTag(
        'w:numPr',
        `<w:numPr><w:ilvl w:val="0"/><w:numId w:val="${escapeXmlAttr(layout.listNumId)}"/></w:numPr>`,
      );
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

function isCjkFontName(name: string): boolean {
  return (
    /[\u4e00-\u9fff]/.test(name) ||
    /^(simsun|nsimsun|simhei|kaiti|fangsong|dengxian|microsoft yahei|pingfang|songti|heiti|hiragino|source han|noto sans sc|noto serif sc|stsong|stkaiti|stfangsong|stheiti|liSu|youyuan)/i.test(
      name.trim(),
    )
  );
}

function updateRPrXml(rPrXml: string, format: ParagraphFormatPatch): string {
  const parsed = parseXml(rPrXml);
  if (!parsed.root) return rPrXml;
  const root = parsed.root;
  const patches: XmlPatch[] = [];
  const toAppend: string[] = [];

  if (format.clearFormatting) {
    const tagsToClear = new Set([
      'w:b',
      'w:bCs',
      'w:i',
      'w:iCs',
      'w:u',
      'w:strike',
      'w:dstrike',
      'w:color',
      'w:highlight',
      'w:vertAlign',
      'w:shd',
    ]);
    for (const child of root.children) {
      if (tagsToClear.has(child.name)) {
        patches.push({ start: child.start, end: child.end, replacement: '' });
      }
    }
    return applyXmlPatches(rPrXml, patches);
  }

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

  if (format.superscript !== undefined || format.subscript !== undefined) {
    const existing = findChild(root, 'w:vertAlign');
    let nextTag = '';
    if (format.superscript) nextTag = '<w:vertAlign w:val="superscript"/>';
    else if (format.subscript) nextTag = '<w:vertAlign w:val="subscript"/>';
    if (existing) {
      patches.push({ start: existing.start, end: existing.end, replacement: nextTag });
    } else if (nextTag) {
      toAppend.push(nextTag);
    }
  }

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
    const fn = format.fontFamily.trim();
    const existing = findChild(root, 'w:rFonts');
    const attrs: Record<string, string> = existing ? { ...existing.attrs } : {};
    if (isCjkFontName(fn)) {
      attrs['w:eastAsia'] = fn;
      if (!attrs['w:ascii']) attrs['w:ascii'] = fn;
      if (!attrs['w:hAnsi']) attrs['w:hAnsi'] = fn;
    } else {
      attrs['w:ascii'] = fn;
      attrs['w:hAnsi'] = fn;
      attrs['w:cs'] = fn;
    }
    const fontTag = `<w:rFonts ${Object.entries(attrs)
      .map(([k, v]) => `${k}="${escapeXmlAttr(v)}"`)
      .join(' ')}/>`;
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

export function patchInsertPageBreakAfter(xml: string, refEl: XmlElement): { xml: string } {
  const pbXml = '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
  const nextXml = applyXmlPatches(xml, [{ start: refEl.end, end: refEl.end, replacement: pbXml }]);
  assertValidXml(nextXml);
  return { xml: nextXml };
}

/**
 * Inserts a genuine Word section break (<w:p><w:pPr><w:sectPr>...) after `refEl`,
 * cloning the body's current page geometry so Windows Word preserves section layout.
 */
export function patchInsertSectionBreakAfter(
  xml: string,
  refEl: XmlElement,
  breakType: 'nextPage' | 'continuous',
): { xml: string } {
  const parsedDoc = parseXml(xml);
  const bodyEl = parsedDoc.root ? findChild(parsedDoc.root, 'w:body') : undefined;
  const bodySect = bodyEl ? findChild(bodyEl, 'w:sectPr') : undefined;
  const pgSz = bodySect ? findChild(bodySect, 'w:pgSz') : undefined;
  const pgMar = bodySect ? findChild(bodySect, 'w:pgMar') : undefined;
  const cols = bodySect ? findChild(bodySect, 'w:cols') : undefined;

  const pgSzXml = pgSz ? xml.slice(pgSz.start, pgSz.end) : '<w:pgSz w:w="11906" w:h="16838"/>';
  const pgMarXml = pgMar
    ? xml.slice(pgMar.start, pgMar.end)
    : '<w:pgMar w:top="1440" w:right="1800" w:bottom="1440" w:left="1800" w:header="851" w:footer="992" w:gutter="0"/>';
  const colsXml = cols ? xml.slice(cols.start, cols.end) : '';

  const secXml = `<w:p><w:pPr><w:sectPr><w:type w:val="${breakType}"/>${pgSzXml}${pgMarXml}${colsXml}</w:sectPr></w:pPr></w:p>`;
  const nextXml = applyXmlPatches(xml, [{ start: refEl.end, end: refEl.end, replacement: secXml }]);
  assertValidXml(nextXml);
  return { xml: nextXml };
}

export function patchInsertTableAfter(
  xml: string,
  refEl: XmlElement,
  rows: number,
  cols: number,
): { xml: string } {
  const rCount = Math.max(1, Math.min(30, Math.floor(rows)));
  const cCount = Math.max(1, Math.min(12, Math.floor(cols)));
  const colW = Math.floor(9000 / cCount);

  const gridCols = Array.from({ length: cCount }, () => `<w:gridCol w:w="${colW}"/>`).join('');
  const trList: string[] = [];

  for (let r = 0; r < rCount; r++) {
    const isHdr = r === 0;
    const cells: string[] = [];
    for (let c = 0; c < cCount; c++) {
      const shd = isHdr ? '<w:shd w:val="clear" w:color="auto" w:fill="EFF6FF"/>' : '';
      const rPr = isHdr ? '<w:rPr><w:b/><w:color w:val="1D4ED8"/></w:rPr>' : '';
      const label = isHdr ? `列 ${c + 1}` : '';
      const run = label ? `<w:r>${rPr}${buildTextTag('w:t', label)}</w:r>` : '';
      cells.push(`<w:tc><w:tcPr><w:tcW w:w="${colW}" w:type="dxa"/>${shd}</w:tcPr><w:p>${run}</w:p></w:tc>`);
    }
    const trPr = isHdr ? '<w:trPr><w:tblHeader/></w:trPr>' : '';
    trList.push(`<w:tr>${trPr}${cells.join('')}</w:tr>`);
  }

  const tblXml =
    `<w:tbl>` +
    `<w:tblPr>` +
    `<w:tblW w:w="9000" w:type="dxa"/>` +
    `<w:tblBorders>` +
    `<w:top w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>` +
    `<w:left w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>` +
    `<w:bottom w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>` +
    `<w:right w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>` +
    `<w:insideH w:val="single" w:sz="4" w:space="0" w:color="E2E8F0"/>` +
    `<w:insideV w:val="single" w:sz="4" w:space="0" w:color="E2E8F0"/>` +
    `</w:tblBorders>` +
    `</w:tblPr>` +
    `<w:tblGrid>${gridCols}</w:tblGrid>` +
    `${trList.join('')}` +
    `</w:tbl>`;

  const nextXml = applyXmlPatches(xml, [{ start: refEl.end, end: refEl.end, replacement: tblXml }]);
  assertValidXml(nextXml);
  return { xml: nextXml };
}

export function patchSetTableCellShading(
  xml: string,
  tblEl: XmlElement,
  rowIndex: number,
  colIndex: number,
  fillHex: string,
): { xml: string } {
  const tr = findChildren(tblEl, 'w:tr')[rowIndex];
  if (!tr) throw new Error(`Row ${rowIndex} not found`);
  const tc = findChildren(tr, 'w:tc')[colIndex];
  if (!tc) throw new Error(`Cell (${rowIndex},${colIndex}) not found`);

  const clean = fillHex.replace(/^#/, '').toUpperCase();
  const shdTag =
    clean === 'NONE' || clean === 'AUTO' || clean === ''
      ? '<w:shd w:val="clear" w:color="auto" w:fill="auto"/>'
      : `<w:shd w:val="clear" w:color="auto" w:fill="${escapeXmlAttr(clean)}"/>`;

  const tcPr = findChild(tc, 'w:tcPr');
  let nextXml: string;
  if (tcPr) {
    const rawTcPr = xml.slice(tcPr.start, tcPr.end);
    const parsed = parseXml(rawTcPr);
    if (!parsed.root) return { xml };
    const existingShd = findChild(parsed.root, 'w:shd');
    const updatedTcPr = existingShd
      ? applyXmlPatches(rawTcPr, [{ start: existingShd.start, end: existingShd.end, replacement: shdTag }])
      : parsed.root.selfClosing
        ? `<w:tcPr>${shdTag}</w:tcPr>`
        : applyXmlPatches(rawTcPr, [
            { start: parsed.root.closeTagStart, end: parsed.root.closeTagStart, replacement: shdTag },
          ]);
    nextXml = applyXmlPatches(xml, [{ start: tcPr.start, end: tcPr.end, replacement: updatedTcPr }]);
  } else {
    nextXml = applyXmlPatches(xml, [
      { start: tc.openTagEnd, end: tc.openTagEnd, replacement: `<w:tcPr>${shdTag}</w:tcPr>` },
    ]);
  }
  assertValidXml(nextXml);
  return { xml: nextXml };
}

export function patchInsertImageAfter(
  xml: string,
  refEl: XmlElement,
  relId: string,
  widthPx: number,
  heightPx: number,
  alt: string,
): { xml: string } {
  // Clamp displayed width inside A4 printable width (~560px) while keeping exact aspect ratio
  const safeW = Math.max(16, Math.min(560, Math.round(widthPx || 320)));
  const ratio = heightPx > 0 && widthPx > 0 ? heightPx / widthPx : 0.6;
  const safeH = Math.max(16, Math.round(safeW * ratio));
  const cx = safeW * 9525;
  const cy = safeH * 9525;

  // Ensure drawing namespaces exist on root <w:document>
  const parsedDoc = parseXml(xml);
  const patches: XmlPatch[] = [];
  if (parsedDoc.root) {
    const rootTagEnd = parsedDoc.root.openTagEnd - 1;
    const neededNs: Array<[string, string]> = [
      ['xmlns:wp', 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'],
      ['xmlns:a', 'http://schemas.openxmlformats.org/drawingml/2006/main'],
      ['xmlns:pic', 'http://schemas.openxmlformats.org/drawingml/2006/picture'],
      ['xmlns:r', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'],
    ];
    const missing = neededNs
      .filter(([k]) => !(k in parsedDoc.root!.attrs))
      .map(([k, v]) => ` ${k}="${v}"`)
      .join('');
    if (missing) {
      patches.push({ start: rootTagEnd, end: rootTagEnd, replacement: missing });
    }
  }

  const docPrId = Math.floor(10000 + Math.random() * 80000);
  const safeAlt = escapeXmlAttr(alt || 'Inserted Image');
  const imgPara =
    `<w:p><w:r><w:drawing>` +
    `<wp:inline distT="0" distB="0" distL="0" distR="0">` +
    `<wp:extent cx="${cx}" cy="${cy}"/>` +
    `<wp:docPr id="${docPrId}" name="${safeAlt}" descr="${safeAlt}"/>` +
    `<wp:cNvGraphicFramePr><a:graphicFrameLocks xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" noChangeAspect="1"/></wp:cNvGraphicFramePr>` +
    `<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">` +
    `<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">` +
    `<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">` +
    `<pic:nvPicPr><pic:cNvPr id="${docPrId}" name="${safeAlt}"/><pic:cNvPicPr/></pic:nvPicPr>` +
    `<pic:blipFill><a:blip r:embed="${escapeXmlAttr(relId)}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
    `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>` +
    `</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`;

  patches.push({ start: refEl.end, end: refEl.end, replacement: imgPara });
  const nextXml = applyXmlPatches(xml, patches);
  assertValidXml(nextXml);
  return { xml: nextXml };
}

/**
 * Surgically accepts or rejects all <w:ins> / <w:del> Track Changes in an XML part.
 */
export function patchResolveAllTrackChanges(
  xml: string,
  mode: 'accept' | 'reject',
): { xml: string; count: number } {
  const parsed = parseXml(xml);
  if (!parsed.root) return { xml, count: 0 };

  const targets: XmlElement[] = [];
  const walk = (node: XmlElement) => {
    for (const c of node.children) {
      if (c.name === 'w:ins' || c.name === 'w:del') {
        targets.push(c);
      } else {
        walk(c);
      }
    }
  };
  walk(parsed.root);
  if (targets.length === 0) return { xml, count: 0 };

  const patches: XmlPatch[] = [];
  for (const el of targets) {
    if (mode === 'accept') {
      if (el.name === 'w:del') {
        patches.push({ start: el.start, end: el.end, replacement: '' });
      } else {
        // Unwrap <w:ins> keeping inner runs verbatim
        const inner = el.selfClosing ? '' : xml.slice(el.openTagEnd, el.closeTagStart);
        patches.push({ start: el.start, end: el.end, replacement: inner });
      }
    } else {
      if (el.name === 'w:ins') {
        patches.push({ start: el.start, end: el.end, replacement: '' });
      } else {
        // Unwrap <w:del> and convert <w:delText ...> back to <w:t ...>
        const inner = el.selfClosing
          ? ''
          : xml
              .slice(el.openTagEnd, el.closeTagStart)
              .replace(/<w:delText\b/g, '<w:t')
              .replace(/<\/w:delText>/g, '</w:t>');
        patches.push({ start: el.start, end: el.end, replacement: inner });
      }
    }
  }

  const nextXml = applyXmlPatches(xml, patches);
  assertValidXml(nextXml);
  return { xml: nextXml, count: targets.length };
}

// Keep extension attributes on a split text node. A space in the middle of
// a sentence may now be at a run edge, where Word needs xml:space="preserve".
function splitTextTag(el: XmlElement, text: string): string {
  let attrs = el.rawAttrs;
  if (needsXmlSpacePreserve(text) && el.attrs['xml:space'] !== 'preserve') {
    attrs = attrs.replace(/\s+xml:space\s*=\s*(?:"[^"]*"|'[^']*')/, '') + ' xml:space="preserve"';
  }
  return `<w:t${attrs}>${escapeXmlText(text)}</w:t>`;
}

/**
 * Split at the caret by closing and reopening only the ancestors it crosses.
 * All other runs, drawings, range markers and opaque XML stay in source order.
 */
export function patchSplitParagraph(
  xml: string,
  pEl: XmlElement,
  offset: number,
): { xml: string; leftText: string; rightText: string } {
  const ranges = new Map<XmlElement, { start: number; end: number }>();
  const { plainText } = collectEditableSlots(pEl, xml, ranges);
  const cut = Math.max(0, Math.min(plainText.length, Math.floor(offset)));
  const splitsSurrogatePair = /[\uD800-\uDBFF]/.test(plainText.charAt(cut - 1)) &&
    /[\uDC00-\uDFFF]/.test(plainText.charAt(cut));
  if (!Number.isFinite(cut) || splitsSurrogatePair) {
    throw new Error('无法在此字符中间分段。');
  }

  // Each step returns just one splice. At a run boundary the entire next
  // run moves unchanged. Inside a run, both halves need its original rPr.
  let nextRevisionId: number | undefined;
  function splitInside(parent: XmlElement, separator: string): XmlPatch {
    for (const [index, child] of parent.children.entries()) {
      const span = ranges.get(child);
      if (!span || span.end <= cut) continue;
      if (span.start === cut) {
        // Zero-width opening markers belong to the following annotated run.
        let first = index;
        while (first > 0 && /^(w:bookmarkStart|w:commentRangeStart|w:permStart)$/.test(parent.children[first - 1].name)) {
          first--;
        }
        const start = parent.children[first].start;
        return { start, end: start, replacement: separator };
      }
      if (child.name === 'w:t') {
        const pos = cut - span.start;
        return {
          start: child.start, end: child.end,
          replacement: splitTextTag(child, child.directText.slice(0, pos)) + separator +
            splitTextTag(child, child.directText.slice(pos)),
        };
      }
      if (child.name === 'w:sdt' || child.name === 'w:fldSimple') {
        throw new Error('无法在内容控件或域内分段，请将光标移到其前后。');
      }

      let opening = xml.slice(child.start, child.openTagEnd);
      if (child.name === 'w:ins') {
        nextRevisionId ??= findNextRevisionId(xml);
        opening = opening.replace(/\bw:id\s*=\s*["']\d+["']/, `w:id="${nextRevisionId++}"`);
      }
      const props = child.name === 'w:r' ? findChild(child, 'w:rPr')
        : child.name === 'w:smartTag' ? findChild(child, 'w:smartTagPr') : undefined;
      if (props) opening += xml.slice(props.start, props.end);
      return splitInside(child, `</${child.name}>${separator}${opening}`);
    }
    throw new Error('无法定位分段位置。');
  }

  const pPr = findChild(pEl, 'w:pPr');
  const patches: XmlPatch[] = [];
  let rightProps = '';
  if (pPr) {
    const remove: XmlElement[] = [];
    const pageBreak = findChild(pPr, 'w:pageBreakBefore');
    if (pageBreak) remove.push(pageBreak);
    // The original section ends after its text, even when part of it moves.
    const section = findChild(pPr, 'w:sectPr');
    if (section) {
      if (cut === plainText.length) remove.push(section);
      else patches.push({ start: section.start, end: section.end, replacement: '' });
    }
    const style = findChild(pPr, 'w:pStyle');
    const edits: XmlPatch[] = [];
    if (cut === plainText.length && style && /^(Heading|标题)\d+$/i.test(getAttr(style, 'val') ?? '')) {
      edits.push({ start: style.start - pPr.start, end: style.end - pPr.start,
        replacement: '<w:pStyle w:val="Normal"/>' });
      const level = findChild(pPr, 'w:outlineLvl');
      if (level) remove.push(level);
    }
    for (const el of remove) {
      edits.push({ start: el.start - pPr.start, end: el.end - pPr.start, replacement: '' });
    }
    rightProps = applyXmlPatches(xml.slice(pPr.start, pPr.end), edits);
  }

  // Locally declared namespaces may be needed by content moved to the right.
  // Do not duplicate the paragraph's identity (w14:paraId, etc.).
  const namespaces = Object.entries(pEl.attrs)
    .filter(([name]) => name === 'xmlns' || name.startsWith('xmlns:'))
    .map(([name, value]) => ` ${name}="${escapeXmlAttr(value)}"`).join('');
  const newParagraph = `<w:p${namespaces}>${rightProps}`;
  const separator = `</w:p>${newParagraph}`;
  if (pEl.selfClosing || cut === plainText.length) {
    patches.push({ start: pEl.end, end: pEl.end, replacement: newParagraph + '</w:p>' });
  } else if (cut === 0) {
    const start = pPr?.end ?? pEl.openTagEnd;
    patches.push({ start, end: start, replacement: separator });
  } else {
    patches.push(splitInside(pEl, separator));
  }
  const nextXml = applyXmlPatches(xml, patches);
  assertValidXml(nextXml);
  return { xml: nextXml, leftText: plainText.slice(0, cut), rightText: plainText.slice(cut) };
}

/**
 * Merges `currentP` into `prevP` (like pressing Backspace at offset 0 in Word).
 * Preserves all runs of both paragraphs and guards against deleting a <w:sectPr>.
 */
export function patchMergeParagraphWithPrevious(
  target: TargetLookupResult,
): { xml: string; joinOffset: number } | null {
  const { xml, previousParagraph: prevP, element: currentP } = target;
  if (!prevP) return null;
  // A section break belongs to the end of the preceding paragraph.
  const prevProps = findChild(prevP, 'w:pPr');
  if (prevProps && findChild(prevProps, 'w:sectPr')) return null;

  const prevSlots = collectEditableSlots(prevP, xml);
  const joinOffset = prevSlots.plainText.length;

  // Extract all non-pPr children of currentP verbatim (runs, hyperlinks, equations, images)
  const pPrCur = findChild(currentP, 'w:pPr');
  const hasSectPr = Boolean(pPrCur && findChild(pPrCur, 'w:sectPr'));
  const innerStart = pPrCur ? pPrCur.end : currentP.openTagEnd;
  const movedXml = currentP.selfClosing ? '' : xml.slice(innerStart, currentP.closeTagStart);

  const patches: XmlPatch[] = [];
  if (movedXml) {
    if (prevP.selfClosing) {
      patches.push({
        start: prevP.start,
        end: prevP.end,
        replacement: `<${prevP.name}${prevP.rawAttrs}>${movedXml}</${prevP.name}>`,
      });
    } else {
      patches.push({ start: prevP.closeTagStart, end: prevP.closeTagStart, replacement: movedXml });
    }
  }

  if (hasSectPr && pPrCur) {
    // Keep section break shell intact
    patches.push({
      start: currentP.start,
      end: currentP.end,
      replacement: `<w:p>${xml.slice(pPrCur.start, pPrCur.end)}</w:p>`,
    });
  } else {
    patches.push({ start: currentP.start, end: currentP.end, replacement: '' });
  }

  const nextXml = applyXmlPatches(xml, patches);
  assertValidXml(nextXml);
  return { xml: nextXml, joinOffset };
}

/**
 * Inserts a new column across every row of a table, cloning adjacent cell formatting.
 */
export function patchInsertTableColumn(
  xml: string,
  tblEl: XmlElement,
  afterColIndex: number,
): { xml: string } {
  const hasGridSpan = collectDescendants(tblEl, (n) => n.name === 'w:gridSpan').length > 0;
  if (hasGridSpan) {
    throw new Error('该表格包含横向合并单元格 (gridSpan)，为防止破坏列网格已锁定列结构');
  }

  const patches: XmlPatch[] = [];
  const tblGrid = findChild(tblEl, 'w:tblGrid');
  if (tblGrid) {
    const cols = findChildren(tblGrid, 'w:gridCol');
    const refCol = cols[Math.min(afterColIndex, cols.length - 1)];
    if (refCol) {
      patches.push({
        start: refCol.end,
        end: refCol.end,
        replacement: xml.slice(refCol.start, refCol.end),
      });
    }
  }

  const rows = findChildren(tblEl, 'w:tr');
  for (const row of rows) {
    const cells = findChildren(row, 'w:tc');
    const refCell = cells[Math.min(afterColIndex, cells.length - 1)];
    if (!refCell) continue;
    const tcPr = findChild(refCell, 'w:tcPr');
    const tcPrXml = tcPr ? xml.slice(tcPr.start, tcPr.end) : '';
    const firstP = findChild(refCell, 'w:p');
    const pPr = firstP ? findChild(firstP, 'w:pPr') : undefined;
    const pPrXml = pPr ? xml.slice(pPr.start, pPr.end) : '';
    patches.push({
      start: refCell.end,
      end: refCell.end,
      replacement: `<w:tc>${tcPrXml}<w:p>${pPrXml}</w:p></w:tc>`,
    });
  }

  const nextXml = applyXmlPatches(xml, patches);
  assertValidXml(nextXml);
  return { xml: nextXml };
}

/**
 * Safely deletes a table column (guards single-column tables and gridSpan merges).
 */
export function patchDeleteTableColumn(
  xml: string,
  tblEl: XmlElement,
  colIndex: number,
): { xml: string } {
  const hasGridSpan = collectDescendants(tblEl, (n) => n.name === 'w:gridSpan').length > 0;
  if (hasGridSpan) {
    throw new Error('该表格包含横向合并单元格 (gridSpan)，为防止破坏列网格已禁止直接删列');
  }

  const rows = findChildren(tblEl, 'w:tr');
  if (rows.length === 0) throw new Error('Empty table');
  const firstRowCols = findChildren(rows[0], 'w:tc');
  if (firstRowCols.length <= 1) throw new Error('表格仅剩 1 列，不能继续删除');

  const patches: XmlPatch[] = [];
  const tblGrid = findChild(tblEl, 'w:tblGrid');
  if (tblGrid) {
    const gridCols = findChildren(tblGrid, 'w:gridCol');
    const targetGridCol = gridCols[colIndex];
    if (targetGridCol) patches.push({ start: targetGridCol.start, end: targetGridCol.end, replacement: '' });
  }

  for (const row of rows) {
    const cells = findChildren(row, 'w:tc');
    const target = cells[colIndex];
    if (target) patches.push({ start: target.start, end: target.end, replacement: '' });
  }

  const nextXml = applyXmlPatches(xml, patches);
  assertValidXml(nextXml);
  return { xml: nextXml };
}

interface GridCellMeta {
  tc: XmlElement;
  rowIndex: number;
  cellIndex: number;
  gridCol: number;
  colSpan: number;
  vMerge?: 'restart' | 'continue';
  rowSpan: number;
}

function analyzeTableGrid(tblEl: XmlElement): {
  rows: XmlElement[];
  grid: GridCellMeta[][];
  colCount: number;
} {
  const rows = findChildren(tblEl, 'w:tr');
  const grid: GridCellMeta[][] = [];
  let colCount = 0;

  for (let r = 0; r < rows.length; r++) {
    const tcs = findChildren(rows[r], 'w:tc');
    const rowMeta: GridCellMeta[] = [];
    let gCol = 0;
    for (let c = 0; c < tcs.length; c++) {
      const tc = tcs[c];
      const tcPr = findChild(tc, 'w:tcPr');
      const gsEl = tcPr ? findChild(tcPr, 'w:gridSpan') : undefined;
      const colSpan = Math.max(1, Number.parseInt(gsEl ? getAttr(gsEl, 'val') ?? '1' : '1', 10) || 1);
      const vmEl = tcPr ? findChild(tcPr, 'w:vMerge') : undefined;
      const vMerge: GridCellMeta['vMerge'] = vmEl
        ? getAttr(vmEl, 'val') === 'restart'
          ? 'restart'
          : 'continue'
        : undefined;
      rowMeta.push({ tc, rowIndex: r, cellIndex: c, gridCol: gCol, colSpan, vMerge, rowSpan: 1 });
      gCol += colSpan;
    }
    colCount = Math.max(colCount, gCol);
    grid.push(rowMeta);
  }

  for (let r = 0; r < grid.length; r++) {
    for (const cell of grid[r]) {
      if (cell.vMerge === 'continue') continue;
      let span = 1;
      for (let nr = r + 1; nr < grid.length; nr++) {
        const below = grid[nr].find((x) => x.gridCol === cell.gridCol);
        if (below && below.vMerge === 'continue') span++;
        else break;
      }
      cell.rowSpan = span;
    }
  }

  return { rows, grid, colCount };
}

function patchTcPrElement(
  rawTcPr: string,
  updates: {
    widthTwips?: number;
    gridSpan?: number | null;
    vMerge?: 'restart' | 'continue' | null;
  },
): string {
  const parsed = parseXml(rawTcPr || '<w:tcPr></w:tcPr>');
  if (!parsed.root) return rawTcPr;
  const root = parsed.root;
  const patches: XmlPatch[] = [];
  const toPrepend: string[] = [];

  const upsert = (tagName: string, replacement: string | null) => {
    const existing = findChild(root, tagName);
    if (existing) {
      patches.push({ start: existing.start, end: existing.end, replacement: replacement ?? '' });
    } else if (replacement) {
      toPrepend.push(replacement);
    }
  };

  if (updates.widthTwips !== undefined) {
    upsert('w:tcW', `<w:tcW w:w="${Math.max(240, Math.round(updates.widthTwips))}" w:type="dxa"/>`);
  }
  if (updates.gridSpan !== undefined) {
    upsert('w:gridSpan', updates.gridSpan && updates.gridSpan > 1 ? `<w:gridSpan w:val="${updates.gridSpan}"/>` : null);
  }
  if (updates.vMerge !== undefined) {
    upsert(
      'w:vMerge',
      updates.vMerge === 'restart'
        ? '<w:vMerge w:val="restart"/>'
        : updates.vMerge === 'continue'
          ? '<w:vMerge/>'
          : null,
    );
  }

  if (root.selfClosing) {
    return `<w:tcPr>${toPrepend.join('')}</w:tcPr>`;
  }
  if (toPrepend.length > 0) {
    patches.push({ start: root.openTagEnd, end: root.openTagEnd, replacement: toPrepend.join('') });
  }
  return applyXmlPatches(rawTcPr, patches);
}

function applyTcPrPatchToCell(
  xml: string,
  tc: XmlElement,
  updates: Parameters<typeof patchTcPrElement>[1],
): XmlPatch {
  const tcPr = findChild(tc, 'w:tcPr');
  if (tcPr) {
    const nextTcPr = patchTcPrElement(xml.slice(tcPr.start, tcPr.end), updates);
    return { start: tcPr.start, end: tcPr.end, replacement: nextTcPr };
  }
  const nextTcPr = patchTcPrElement('<w:tcPr></w:tcPr>', updates);
  if (tc.selfClosing) {
    return { start: tc.start, end: tc.end, replacement: `<${tc.name}${tc.rawAttrs}>${nextTcPr}<w:p/></${tc.name}>` };
  }
  return { start: tc.openTagEnd, end: tc.openTagEnd, replacement: nextTcPr };
}

function getCellBodyInnerXml(xml: string, tc: XmlElement): string {
  if (tc.selfClosing) return '';
  const tcPr = findChild(tc, 'w:tcPr');
  const start = tcPr ? tcPr.end : tc.openTagEnd;
  return xml.slice(start, tc.closeTagStart);
}

function isCellContentTriviallyEmpty(tc: XmlElement): boolean {
  const texts = collectDescendants(tc, (n) => n.name === 'w:t').map((n) => n.directText).join('');
  if (texts.trim().length > 0) return false;
  const hasObjects = collectDescendants(
    tc,
    (n) =>
      n.name === 'w:drawing' ||
      n.name === 'w:pict' ||
      n.localName === 'oMath' ||
      n.name === 'w:tbl',
  ).length > 0;
  return !hasObjects;
}

function readTableGridWidthsTwips(tblEl: XmlElement, colCount: number): number[] {
  const tblGrid = findChild(tblEl, 'w:tblGrid');
  if (tblGrid) {
    const cols = findChildren(tblGrid, 'w:gridCol')
      .map((gc) => Number.parseInt(getAttr(gc, 'w') ?? '0', 10))
      .filter((w) => Number.isFinite(w) && w > 0);
    if (cols.length === colCount) return cols;
  }
  const perCol = Math.max(720, Math.round(9000 / Math.max(1, colCount)));
  return Array(colCount).fill(perCol);
}

/**
 * Surgically updates <w:tblGrid>, <w:tblW>, and every cell's <w:tcW> to match
 * `colWidthsPt`, preserving all borders, shading, spans, and cell content.
 */
export function patchResizeTableColumns(
  xml: string,
  tblEl: XmlElement,
  colWidthsPt: number[],
): { xml: string; changed: boolean } {
  const { grid, colCount } = analyzeTableGrid(tblEl);
  if (colCount === 0 || colWidthsPt.length !== colCount) {
    throw new Error(`表格列宽数量不匹配：需要 ${colCount} 列，收到 ${colWidthsPt.length} 列`);
  }

  const twips = colWidthsPt.map((pt) => Math.max(360, Math.round(pt * 20)));
  const totalTwips = twips.reduce((a, b) => a + b, 0);
  const patches: XmlPatch[] = [];

  const tblPr = findChild(tblEl, 'w:tblPr');
  const tblWXml = `<w:tblW w:w="${totalTwips}" w:type="dxa"/>`;
  if (tblPr) {
    const existingW = findChild(tblPr, 'w:tblW');
    if (existingW) {
      patches.push({ start: existingW.start, end: existingW.end, replacement: tblWXml });
    } else if (tblPr.selfClosing) {
      patches.push({ start: tblPr.start, end: tblPr.end, replacement: `<w:tblPr>${tblWXml}</w:tblPr>` });
    } else {
      patches.push({ start: tblPr.openTagEnd, end: tblPr.openTagEnd, replacement: tblWXml });
    }
  } else {
    patches.push({ start: tblEl.openTagEnd, end: tblEl.openTagEnd, replacement: `<w:tblPr>${tblWXml}</w:tblPr>` });
  }

  const gridXml = `<w:tblGrid>${twips.map((w) => `<w:gridCol w:w="${w}"/>`).join('')}</w:tblGrid>`;
  const existingGrid = findChild(tblEl, 'w:tblGrid');
  if (existingGrid) {
    patches.push({ start: existingGrid.start, end: existingGrid.end, replacement: gridXml });
  } else {
    const pos = tblPr ? tblPr.end : tblEl.openTagEnd;
    patches.push({ start: pos, end: pos, replacement: gridXml });
  }

  for (const row of grid) {
    for (const cell of row) {
      let cellTwips = 0;
      for (let i = 0; i < cell.colSpan && cell.gridCol + i < twips.length; i++) {
        cellTwips += twips[cell.gridCol + i];
      }
      patches.push(applyTcPrPatchToCell(xml, cell.tc, { widthTwips: cellTwips }));
    }
  }

  const nextXml = applyXmlPatches(xml, patches);
  if (nextXml === xml) return { xml, changed: false };
  assertValidXml(nextXml);
  return { xml: nextXml, changed: true };
}

/**
 * Surgically merges a table cell with its adjacent right or bottom neighbor,
 * enforcing strict rectangular OOXML grid invariants so Word opens cleanly.
 */
export function patchMergeTableCells(
  xml: string,
  tblEl: XmlElement,
  rowIndex: number,
  colIndex: number,
  direction: 'right' | 'down',
): { xml: string; changed: boolean } {
  const { grid, colCount } = analyzeTableGrid(tblEl);
  const row = grid[rowIndex];
  const cellA = row?.[colIndex];
  if (!cellA || cellA.vMerge === 'continue') {
    throw new Error('当前单元格无法合并');
  }

  const gridTwips = readTableGridWidthsTwips(tblEl, colCount);
  const patches: XmlPatch[] = [];

  if (direction === 'right') {
    const cellB = row[colIndex + 1];
    if (!cellB || cellB.vMerge === 'continue') {
      throw new Error('右侧没有可合并的相邻单元格');
    }
    if (cellA.rowSpan !== cellB.rowSpan) {
      throw new Error('左右相邻单元格跨行数不一致，无法形成合法矩形合并');
    }

    const newColSpan = cellA.colSpan + cellB.colSpan;
    let combinedTwips = 0;
    for (let i = 0; i < newColSpan && cellA.gridCol + i < gridTwips.length; i++) {
      combinedTwips += gridTwips[cellA.gridCol + i];
    }

    patches.push(
      applyTcPrPatchToCell(xml, cellA.tc, {
        gridSpan: newColSpan,
        widthTwips: combinedTwips,
      }),
    );
    if (!isCellContentTriviallyEmpty(cellB.tc)) {
      const moved = getCellBodyInnerXml(xml, cellB.tc);
      if (moved) {
        patches.push({ start: cellA.tc.closeTagStart, end: cellA.tc.closeTagStart, replacement: moved });
      }
    }
    patches.push({ start: cellB.tc.start, end: cellB.tc.end, replacement: '' });

    for (let r = rowIndex + 1; r < rowIndex + cellA.rowSpan; r++) {
      const contA = grid[r]?.find((c) => c.gridCol === cellA.gridCol);
      const contB = grid[r]?.find((c) => c.gridCol === cellB.gridCol);
      if (contA && contB) {
        patches.push(
          applyTcPrPatchToCell(xml, contA.tc, {
            gridSpan: newColSpan,
            widthTwips: combinedTwips,
          }),
        );
        patches.push({ start: contB.tc.start, end: contB.tc.end, replacement: '' });
      }
    }
  } else {
    const nextRowIdx = rowIndex + cellA.rowSpan;
    const cellB = grid[nextRowIdx]?.find((c) => c.gridCol === cellA.gridCol);
    if (!cellB) {
      throw new Error('下方没有可合并的相邻单元格');
    }
    if (cellB.colSpan !== cellA.colSpan) {
      throw new Error('上下相邻单元格跨列数不一致，无法形成合法矩形合并');
    }

    patches.push(applyTcPrPatchToCell(xml, cellA.tc, { vMerge: 'restart' }));
    if (!isCellContentTriviallyEmpty(cellB.tc)) {
      const moved = getCellBodyInnerXml(xml, cellB.tc);
      if (moved) {
        patches.push({ start: cellA.tc.closeTagStart, end: cellA.tc.closeTagStart, replacement: moved });
      }
    }
    const bTcPr = findChild(cellB.tc, 'w:tcPr');
    const nextBTcPr = patchTcPrElement(bTcPr ? xml.slice(bTcPr.start, bTcPr.end) : '<w:tcPr></w:tcPr>', {
      vMerge: 'continue',
    });
    patches.push({
      start: cellB.tc.start,
      end: cellB.tc.end,
      replacement: `<w:tc>${nextBTcPr}<w:p/></w:tc>`,
    });
  }

  const nextXml = applyXmlPatches(xml, patches);
  assertValidXml(nextXml);
  return { xml: nextXml, changed: true };
}

/**
 * Splits a merged cell back into its underlying grid cells, OR splits a normal
 * 1x1 cell horizontally into 2 cells while updating <w:tblGrid> and other rows'
 * <w:gridSpan> so every row matches the exact grid width.
 */
export function patchSplitTableCell(
  xml: string,
  tblEl: XmlElement,
  rowIndex: number,
  colIndex: number,
): { xml: string; changed: boolean } {
  const { grid, colCount } = analyzeTableGrid(tblEl);
  const cellA = grid[rowIndex]?.[colIndex];
  if (!cellA || cellA.vMerge === 'continue') {
    throw new Error('无法拆分该单元格');
  }

  const gridTwips = readTableGridWidthsTwips(tblEl, colCount);
  const patches: XmlPatch[] = [];

  if (cellA.colSpan > 1 || cellA.rowSpan > 1) {
    const baseTcPr = findChild(cellA.tc, 'w:tcPr');
    const rawBaseTcPr = baseTcPr ? xml.slice(baseTcPr.start, baseTcPr.end) : '<w:tcPr></w:tcPr>';

    for (let r = rowIndex; r < rowIndex + cellA.rowSpan; r++) {
      const target = grid[r]?.find((c) => c.gridCol === cellA.gridCol);
      if (!target) continue;
      const firstColTwips = gridTwips[cellA.gridCol] ?? 1800;
      patches.push(
        applyTcPrPatchToCell(xml, target.tc, {
          gridSpan: null,
          vMerge: null,
          widthTwips: firstColTwips,
        }),
      );
      if (cellA.colSpan > 1) {
        const clones: string[] = [];
        for (let k = 1; k < cellA.colSpan; k++) {
          const w = gridTwips[cellA.gridCol + k] ?? firstColTwips;
          const cloneTcPr = patchTcPrElement(rawBaseTcPr, {
            gridSpan: null,
            vMerge: null,
            widthTwips: w,
          });
          clones.push(`<w:tc>${cloneTcPr}<w:p/></w:tc>`);
        }
        patches.push({ start: target.tc.end, end: target.tc.end, replacement: clones.join('') });
      }
    }
  } else {
    const origW = gridTwips[cellA.gridCol] ?? 2400;
    const w1 = Math.max(360, Math.floor(origW / 2));
    const w2 = Math.max(360, origW - w1);
    const nextGridTwips = [
      ...gridTwips.slice(0, cellA.gridCol),
      w1,
      w2,
      ...gridTwips.slice(cellA.gridCol + 1),
    ];

    const gridXml = `<w:tblGrid>${nextGridTwips.map((w) => `<w:gridCol w:w="${w}"/>`).join('')}</w:tblGrid>`;
    const existingGrid = findChild(tblEl, 'w:tblGrid');
    const tblPr = findChild(tblEl, 'w:tblPr');
    if (existingGrid) {
      patches.push({ start: existingGrid.start, end: existingGrid.end, replacement: gridXml });
    } else {
      const pos = tblPr ? tblPr.end : tblEl.openTagEnd;
      patches.push({ start: pos, end: pos, replacement: gridXml });
    }

    const baseTcPr = findChild(cellA.tc, 'w:tcPr');
    const rawBaseTcPr = baseTcPr ? xml.slice(baseTcPr.start, baseTcPr.end) : '<w:tcPr></w:tcPr>';
    patches.push(applyTcPrPatchToCell(xml, cellA.tc, { widthTwips: w1 }));
    const siblingTcPr = patchTcPrElement(rawBaseTcPr, { gridSpan: null, vMerge: null, widthTwips: w2 });
    patches.push({
      start: cellA.tc.end,
      end: cellA.tc.end,
      replacement: `<w:tc>${siblingTcPr}<w:p/></w:tc>`,
    });

    for (let r = 0; r < grid.length; r++) {
      if (r === rowIndex) continue;
      const cover = grid[r].find(
        (c) => cellA.gridCol >= c.gridCol && cellA.gridCol < c.gridCol + c.colSpan,
      );
      if (cover) {
        patches.push(applyTcPrPatchToCell(xml, cover.tc, { gridSpan: cover.colSpan + 1 }));
      }
    }
  }

  const nextXml = applyXmlPatches(xml, patches);
  assertValidXml(nextXml);
  return { xml: nextXml, changed: true };
}

/**
 * Applies a standard Word table border preset:
 * - 'three-line': Academic Chinese three-line table (1.5pt top/bottom, 0.75pt header bottom, no vertical lines)
 * - 'grid': Clean all-borders grid
 * - 'borderless': No borders
 */
export function patchApplyTablePreset(
  xml: string,
  tblEl: XmlElement,
  preset: 'grid' | 'three-line' | 'borderless',
): { xml: string } {
  const bordersXml =
    preset === 'three-line'
      ? `<w:tblBorders><w:top w:val="single" w:sz="12" w:space="0" w:color="000000"/><w:bottom w:val="single" w:sz="12" w:space="0" w:color="000000"/><w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/></w:tblBorders>`
      : preset === 'borderless'
        ? `<w:tblBorders><w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/></w:tblBorders>`
        : `<w:tblBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/><w:left w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/><w:right w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/><w:insideH w:val="single" w:sz="4" w:space="0" w:color="E2E8F0"/><w:insideV w:val="single" w:sz="4" w:space="0" w:color="E2E8F0"/></w:tblBorders>`;

  const patches: XmlPatch[] = [];
  const tblPr = findChild(tblEl, 'w:tblPr');
  if (tblPr) {
    const existingBorders = findChild(tblPr, 'w:tblBorders');
    if (existingBorders) {
      patches.push({ start: existingBorders.start, end: existingBorders.end, replacement: bordersXml });
    } else if (tblPr.selfClosing) {
      patches.push({ start: tblPr.start, end: tblPr.end, replacement: `<w:tblPr>${bordersXml}</w:tblPr>` });
    } else {
      patches.push({ start: tblPr.closeTagStart, end: tblPr.closeTagStart, replacement: bordersXml });
    }
  } else {
    patches.push({ start: tblEl.openTagEnd, end: tblEl.openTagEnd, replacement: `<w:tblPr>${bordersXml}</w:tblPr>` });
  }

  // Update header row cell borders & shading for three-line / reset for grid
  const rows = findChildren(tblEl, 'w:tr');
  if (rows.length > 0) {
    const headerCells = findChildren(rows[0], 'w:tc');
    for (const tc of headerCells) {
      const tcPr = findChild(tc, 'w:tcPr');
      const headerBottomXml =
        preset === 'three-line'
          ? '<w:tcBorders><w:bottom w:val="single" w:sz="6" w:space="0" w:color="000000"/></w:tcBorders>'
          : '';
      if (tcPr) {
        const rawTcPr = xml.slice(tcPr.start, tcPr.end);
        const parsedTcPr = parseXml(rawTcPr);
        if (parsedTcPr.root) {
          const innerPatches: XmlPatch[] = [];
          const existingTcBorders = findChild(parsedTcPr.root, 'w:tcBorders');
          if (existingTcBorders) {
            innerPatches.push({
              start: existingTcBorders.start,
              end: existingTcBorders.end,
              replacement: headerBottomXml,
            });
          } else if (headerBottomXml && !parsedTcPr.root.selfClosing) {
            innerPatches.push({
              start: parsedTcPr.root.closeTagStart,
              end: parsedTcPr.root.closeTagStart,
              replacement: headerBottomXml,
            });
          }
          if (preset === 'three-line') {
            const shd = findChild(parsedTcPr.root, 'w:shd');
            if (shd) {
              innerPatches.push({
                start: shd.start,
                end: shd.end,
                replacement: '<w:shd w:val="clear" w:color="auto" w:fill="auto"/>',
              });
            }
          }
          if (innerPatches.length > 0) {
            patches.push({
              start: tcPr.start,
              end: tcPr.end,
              replacement: applyXmlPatches(rawTcPr, innerPatches),
            });
          }
        }
      } else if (headerBottomXml) {
        patches.push({
          start: tc.openTagEnd,
          end: tc.openTagEnd,
          replacement: `<w:tcPr>${headerBottomXml}</w:tcPr>`,
        });
      }
    }
  }

  const nextXml = applyXmlPatches(xml, patches);
  assertValidXml(nextXml);
  return { xml: nextXml };
}

export function patchSetTableCellVerticalAlign(
  xml: string,
  tblEl: XmlElement,
  rowIndex: number,
  colIndex: number,
  vAlign: 'top' | 'center' | 'bottom',
): { xml: string } {
  const tr = findChildren(tblEl, 'w:tr')[rowIndex];
  if (!tr) throw new Error(`Row ${rowIndex} not found`);
  const tc = findChildren(tr, 'w:tc')[colIndex];
  if (!tc) throw new Error(`Cell (${rowIndex},${colIndex}) not found`);

  const vAlignTag = `<w:vAlign w:val="${vAlign}"/>`;
  const tcPr = findChild(tc, 'w:tcPr');
  let nextXml: string;
  if (tcPr) {
    const raw = xml.slice(tcPr.start, tcPr.end);
    const parsed = parseXml(raw);
    if (!parsed.root) return { xml };
    const existing = findChild(parsed.root, 'w:vAlign');
    const updated = existing
      ? applyXmlPatches(raw, [{ start: existing.start, end: existing.end, replacement: vAlignTag }])
      : parsed.root.selfClosing
        ? `<w:tcPr>${vAlignTag}</w:tcPr>`
        : applyXmlPatches(raw, [{ start: parsed.root.closeTagStart, end: parsed.root.closeTagStart, replacement: vAlignTag }]);
    nextXml = applyXmlPatches(xml, [{ start: tcPr.start, end: tcPr.end, replacement: updated }]);
  } else {
    nextXml = applyXmlPatches(xml, [
      { start: tc.openTagEnd, end: tc.openTagEnd, replacement: `<w:tcPr>${vAlignTag}</w:tcPr>` },
    ]);
  }
  assertValidXml(nextXml);
  return { xml: nextXml };
}

export function patchResizeImage(
  xml: string,
  pEl: XmlElement,
  relId: string,
  widthPx: number,
  heightPx: number,
): { xml: string; changed: boolean } {
  const drawings = collectDescendants(pEl, (n) => n.name === 'w:drawing');
  const cx = Math.max(16, Math.round(widthPx)) * 9525;
  const cy = Math.max(16, Math.round(heightPx)) * 9525;
  const patches: XmlPatch[] = [];

  for (const d of drawings) {
    const blip = collectDescendants(d, (n) => n.localName === 'blip')[0];
    const id = blip ? getAttr(blip, 'embed') ?? getAttr(blip, 'link') : undefined;
    if (id !== relId) continue;

    for (const ext of collectDescendants(d, (n) => n.localName === 'extent' || n.localName === 'ext')) {
      if (ext.attrs.cx === undefined || ext.attrs.cy === undefined) continue;
      const attrs = { ...ext.attrs, cx: String(cx), cy: String(cy) };
      const attrStr = Object.entries(attrs)
        .map(([k, v]) => `${k}="${escapeXmlAttr(v)}"`)
        .join(' ');
      patches.push({
        start: ext.start,
        end: ext.end,
        replacement: ext.selfClosing ? `<${ext.name} ${attrStr}/>` : `<${ext.name} ${attrStr}>${xml.slice(ext.openTagEnd, ext.closeTagStart)}</${ext.name}>`,
      });
    }
  }

  if (patches.length === 0) return { xml, changed: false };
  const nextXml = applyXmlPatches(xml, patches);
  assertValidXml(nextXml);
  return { xml: nextXml, changed: true };
}

/**
 * Surgically switches an embedded image between inline (<wp:inline>) and
 * anchored text-wrapping modes (<wp:anchor> with wrapSquare / wrapTopAndBottom),
 * keeping <wp:extent>, <wp:docPr>, and <a:graphic> verbatim.
 */
export function patchSetImageWrapMode(
  xml: string,
  pEl: XmlElement,
  relId: string,
  wrapMode: ImageWrapMode,
): { xml: string; changed: boolean } {
  const drawings = collectDescendants(pEl, (n) => n.name === 'w:drawing');
  const patches: XmlPatch[] = [];

  for (const d of drawings) {
    const blip = collectDescendants(d, (n) => n.localName === 'blip')[0];
    const id = blip ? getAttr(blip, 'embed') ?? getAttr(blip, 'link') : undefined;
    if (id !== relId) continue;

    const wrapper = d.children.find((c) => c.localName === 'inline' || c.localName === 'anchor');
    if (!wrapper) continue;

    const extent = wrapper.children.find((c) => c.localName === 'extent');
    const effectExtent = wrapper.children.find((c) => c.localName === 'effectExtent');
    const docPr = wrapper.children.find((c) => c.localName === 'docPr');
    const cNv = wrapper.children.find((c) => c.localName === 'cNvGraphicFramePr');
    const graphic = wrapper.children.find((c) => c.localName === 'graphic');
    if (!extent || !docPr || !graphic) continue;

    const extentXml = xml.slice(extent.start, extent.end);
    const effectExtentXml = effectExtent
      ? xml.slice(effectExtent.start, effectExtent.end)
      : '<wp:effectExtent l="0" t="0" r="0" b="0"/>';
    const docPrXml = xml.slice(docPr.start, docPr.end);
    const cNvXml = cNv ? xml.slice(cNv.start, cNv.end) : '<wp:cNvGraphicFramePr/>';
    const graphicXml = xml.slice(graphic.start, graphic.end);

    let replacement: string;
    if (wrapMode === 'inline') {
      replacement =
        `<wp:inline distT="0" distB="0" distL="0" distR="0">` +
        `${extentXml}${effectExtentXml}${docPrXml}${cNvXml}${graphicXml}</wp:inline>`;
    } else {
      const align =
        wrapMode === 'square-right' ? 'right' : wrapMode === 'top-bottom' ? 'center' : 'left';
      const wrapEl =
        wrapMode === 'top-bottom'
          ? '<wp:wrapTopAndBottom/>'
          : '<wp:wrapSquare wrapText="bothSides"/>';
      replacement =
        `<wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="251658240" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">` +
        `<wp:simplePos x="0" y="0"/>` +
        `<wp:positionH relativeFrom="column"><wp:align>${align}</wp:align></wp:positionH>` +
        `<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>` +
        `${extentXml}${effectExtentXml}${wrapEl}${docPrXml}${cNvXml}${graphicXml}</wp:anchor>`;
    }

    patches.push({ start: wrapper.start, end: wrapper.end, replacement });
  }

  if (patches.length === 0) return { xml, changed: false };
  const nextXml = applyXmlPatches(xml, patches);
  if (nextXml === xml) return { xml, changed: false };
  assertValidXml(nextXml);
  return { xml: nextXml, changed: true };
}

export function patchDeleteImage(
  xml: string,
  pEl: XmlElement,
  relId: string,
): { xml: string; changed: boolean } {
  const runs = collectDescendants(pEl, (n) => n.name === 'w:r');
  for (const r of runs) {
    const drawing = findChild(r, 'w:drawing');
    if (!drawing) continue;
    const blip = collectDescendants(drawing, (n) => n.localName === 'blip')[0];
    const id = blip ? getAttr(blip, 'embed') ?? getAttr(blip, 'link') : undefined;
    if (id !== relId) continue;

    // Remove only the <w:drawing> (or the whole <w:r> if it holds nothing else)
    const onlyDrawing = r.children.every((c) => c.name === 'w:rPr' || c.name === 'w:drawing');
    const target = onlyDrawing ? r : drawing;
    const nextXml = applyXmlPatches(xml, [{ start: target.start, end: target.end, replacement: '' }]);
    assertValidXml(nextXml);
    return { xml: nextXml, changed: true };
  }
  return { xml, changed: false };
}

export function patchInsertHyperlinkInParagraph(
  xml: string,
  pEl: XmlElement,
  relId: string,
  linkText: string,
): { xml: string } {
  const hlXml = `<w:hyperlink r:id="${escapeXmlAttr(relId)}" w:history="1"><w:r><w:rPr><w:color w:val="2563EB"/><w:u w:val="single"/></w:rPr>${buildTextTag('w:t', linkText)}</w:r></w:hyperlink>`;
  const patch: XmlPatch = pEl.selfClosing
    ? { start: pEl.start, end: pEl.end, replacement: `<${pEl.name}${pEl.rawAttrs}>${hlXml}</${pEl.name}>` }
    : { start: pEl.closeTagStart, end: pEl.closeTagStart, replacement: hlXml };
  const nextXml = applyXmlPatches(xml, [patch]);
  assertValidXml(nextXml);
  return { xml: nextXml };
}

export function patchAttachCommentToParagraph(
  xml: string,
  pEl: XmlElement,
  commentId: string,
): { xml: string } {
  const pPr = findChild(pEl, 'w:pPr');
  const startPos = pPr ? pPr.end : pEl.openTagEnd;
  const startTag = `<w:commentRangeStart w:id="${escapeXmlAttr(commentId)}"/>`;
  const endTag = `<w:commentRangeEnd w:id="${escapeXmlAttr(commentId)}"/><w:r><w:commentReference w:id="${escapeXmlAttr(commentId)}"/></w:r>`;

  if (pEl.selfClosing) {
    const nextXml = applyXmlPatches(xml, [
      {
        start: pEl.start,
        end: pEl.end,
        replacement: `<${pEl.name}${pEl.rawAttrs}>${startTag}${endTag}</${pEl.name}>`,
      },
    ]);
    assertValidXml(nextXml);
    return { xml: nextXml };
  }

  const nextXml = applyXmlPatches(xml, [
    { start: startPos, end: startPos, replacement: startTag },
    { start: pEl.closeTagStart, end: pEl.closeTagStart, replacement: endTag },
  ]);
  assertValidXml(nextXml);
  return { xml: nextXml };
}

export function patchRemoveCommentAnchors(xml: string, commentId: string): { xml: string } {
  const parsed = parseXml(xml);
  if (!parsed.root) return { xml };
  const patches: XmlPatch[] = [];

  const nodes = collectDescendants(
    parsed.root,
    (n) =>
      (n.name === 'w:commentRangeStart' ||
        n.name === 'w:commentRangeEnd' ||
        n.name === 'w:commentReference') &&
      getAttr(n, 'id') === commentId,
  );
  for (const n of nodes) {
    patches.push({ start: n.start, end: n.end, replacement: '' });
  }
  if (patches.length === 0) return { xml };
  const nextXml = applyXmlPatches(xml, patches);
  assertValidXml(nextXml);
  return { xml: nextXml };
}

const SECTPR_AFTER_PGSZ = new Set([
  'w:pgMar',
  'w:paperSrc',
  'w:pgBorders',
  'w:lnNumType',
  'w:pgNumType',
  'w:cols',
  'w:formProt',
  'w:vAlign',
  'w:noEndnote',
  'w:titlePg',
  'w:textDirection',
  'w:bidi',
  'w:rtlGutter',
  'w:docGrid',
]);

const SECTPR_AFTER_PGMAR = new Set([
  'w:paperSrc',
  'w:pgBorders',
  'w:lnNumType',
  'w:pgNumType',
  'w:cols',
  'w:formProt',
  'w:vAlign',
  'w:noEndnote',
  'w:titlePg',
  'w:textDirection',
  'w:bidi',
  'w:rtlGutter',
  'w:docGrid',
]);

function serializeXmlAttrs(attrs: Record<string, string>): string {
  return Object.entries(attrs)
    .map(([k, v]) => `${k}="${escapeXmlAttr(v)}"`)
    .join(' ');
}

function patchSingleSectPrXml(rawSectPr: string, patch: Partial<PageSetup>): string {
  const parsedSect = parseXml(rawSectPr);
  if (!parsedSect.root) return rawSectPr;
  const sectRoot = parsedSect.root;

  const cur = parsePageSetup(sectRoot);
  let widthPt = patch.widthPt !== undefined ? Math.max(144, patch.widthPt) : cur.widthPt;
  let heightPt = patch.heightPt !== undefined ? Math.max(144, patch.heightPt) : cur.heightPt;
  if (patch.orientation === 'landscape' && widthPt < heightPt) {
    [widthPt, heightPt] = [heightPt, widthPt];
  } else if (patch.orientation === 'portrait' && widthPt > heightPt) {
    [widthPt, heightPt] = [heightPt, widthPt];
  }
  const isLandscape = patch.orientation ? patch.orientation === 'landscape' : widthPt > heightPt;

  const touchSize =
    patch.widthPt !== undefined || patch.heightPt !== undefined || patch.orientation !== undefined;
  const touchMargins =
    patch.marginTopPt !== undefined ||
    patch.marginRightPt !== undefined ||
    patch.marginBottomPt !== undefined ||
    patch.marginLeftPt !== undefined;
  const touchCols =
    patch.columnCount !== undefined ||
    patch.columnSpacePt !== undefined ||
    patch.columnSeparator !== undefined;
  const touchPgNum =
    patch.pageNumberFormat !== undefined || patch.pageNumberStart !== undefined;
  const touchTitlePg = patch.differentFirstPage !== undefined;

  if (!touchSize && !touchMargins && !touchCols && !touchPgNum && !touchTitlePg) return rawSectPr;

  let nextTop = patch.marginTopPt !== undefined ? Math.max(0, patch.marginTopPt) : cur.marginTopPt;
  let nextBottom = patch.marginBottomPt !== undefined ? Math.max(0, patch.marginBottomPt) : cur.marginBottomPt;
  let nextLeft = patch.marginLeftPt !== undefined ? Math.max(0, patch.marginLeftPt) : cur.marginLeftPt;
  let nextRight = patch.marginRightPt !== undefined ? Math.max(0, patch.marginRightPt) : cur.marginRightPt;

  let marginsClamped = false;
  if (nextLeft + nextRight > widthPt - 72 && nextLeft + nextRight > 0) {
    const scale = Math.max(0, widthPt - 72) / (nextLeft + nextRight);
    nextLeft = Math.round(nextLeft * scale * 10) / 10;
    nextRight = Math.round(nextRight * scale * 10) / 10;
    marginsClamped = true;
  }
  if (nextTop + nextBottom > heightPt - 72 && nextTop + nextBottom > 0) {
    const scale = Math.max(0, heightPt - 72) / (nextTop + nextBottom);
    nextTop = Math.round(nextTop * scale * 10) / 10;
    nextBottom = Math.round(nextBottom * scale * 10) / 10;
    marginsClamped = true;
  }

  const sectPatches: XmlPatch[] = [];
  const existingPgSz = findChild(sectRoot, 'w:pgSz');
  const existingPgMar = findChild(sectRoot, 'w:pgMar');
  const existingPgNumType = findChild(sectRoot, 'w:pgNumType');
  const existingCols = findChild(sectRoot, 'w:cols');
  const existingTitlePg = findChild(sectRoot, 'w:titlePg');

  let pgSzXml: string | null = null;
  if (touchSize) {
    const attrs: Record<string, string> = existingPgSz ? { ...existingPgSz.attrs } : {};
    if (patch.widthPt !== undefined || patch.heightPt !== undefined) {
      delete attrs['w:code'];
    }
    attrs['w:w'] = String(Math.round(widthPt * 20));
    attrs['w:h'] = String(Math.round(heightPt * 20));
    if (isLandscape) attrs['w:orient'] = 'landscape';
    else delete attrs['w:orient'];
    pgSzXml = `<w:pgSz ${serializeXmlAttrs(attrs)}/>`;
  }

  let pgMarXml: string | null = null;
  if (touchMargins || marginsClamped) {
    const attrs: Record<string, string> = existingPgMar
      ? { ...existingPgMar.attrs }
      : {
          'w:top': String(Math.round(cur.marginTopPt * 20)),
          'w:right': String(Math.round(cur.marginRightPt * 20)),
          'w:bottom': String(Math.round(cur.marginBottomPt * 20)),
          'w:left': String(Math.round(cur.marginLeftPt * 20)),
          'w:header': '851',
          'w:footer': '992',
          'w:gutter': '0',
        };
    if (patch.marginTopPt !== undefined || marginsClamped) attrs['w:top'] = String(Math.round(nextTop * 20));
    if (patch.marginRightPt !== undefined || marginsClamped) attrs['w:right'] = String(Math.round(nextRight * 20));
    if (patch.marginBottomPt !== undefined || marginsClamped) attrs['w:bottom'] = String(Math.round(nextBottom * 20));
    if (patch.marginLeftPt !== undefined || marginsClamped) attrs['w:left'] = String(Math.round(nextLeft * 20));
    pgMarXml = `<w:pgMar ${serializeXmlAttrs(attrs)}/>`;
  }

  let pgNumXml: string | null = null;
  if (touchPgNum) {
    const attrs: Record<string, string> = existingPgNumType ? { ...existingPgNumType.attrs } : {};
    const fmt = patch.pageNumberFormat ?? cur.pageNumberFormat ?? 'decimal';
    attrs['w:fmt'] = fmt;
    if (patch.pageNumberStart !== undefined) {
      if (patch.pageNumberStart >= 1) attrs['w:start'] = String(Math.floor(patch.pageNumberStart));
      else delete attrs['w:start'];
    }
    pgNumXml = `<w:pgNumType ${serializeXmlAttrs(attrs)}/>`;
  }

  let colsXml: string | null = null;
  if (touchCols) {
    const nextCount = Math.max(1, Math.min(4, Math.round(patch.columnCount ?? cur.columnCount ?? 1)));
    const nextSpacePt = Math.max(0, patch.columnSpacePt ?? cur.columnSpacePt ?? 21.25);
    const nextSep = patch.columnSeparator !== undefined ? patch.columnSeparator : Boolean(cur.columnSeparator);
    const attrs: Record<string, string> = {
      'w:space': String(Math.round(nextSpacePt * 20)),
    };
    if (nextCount > 1) {
      attrs['w:num'] = String(nextCount);
      if (nextSep) attrs['w:sep'] = '1';
    }
    colsXml = `<w:cols ${serializeXmlAttrs(attrs)}/>`;
  }

  const SECTPR_AFTER_PGNUM = new Set([
    'w:cols',
    'w:formProt',
    'w:vAlign',
    'w:noEndnote',
    'w:titlePg',
    'w:textDirection',
    'w:bidi',
    'w:rtlGutter',
    'w:docGrid',
  ]);
  const SECTPR_AFTER_COLS = new Set([
    'w:formProt',
    'w:vAlign',
    'w:noEndnote',
    'w:titlePg',
    'w:textDirection',
    'w:bidi',
    'w:rtlGutter',
    'w:docGrid',
  ]);
  const SECTPR_AFTER_TITLEPG = new Set([
    'w:textDirection',
    'w:bidi',
    'w:rtlGutter',
    'w:docGrid',
  ]);

  if (sectRoot.selfClosing) {
    const titleTag = touchTitlePg && patch.differentFirstPage ? '<w:titlePg/>' : '';
    return `<w:sectPr>${pgSzXml ?? ''}${pgMarXml ?? ''}${pgNumXml ?? ''}${colsXml ?? ''}${titleTag}</w:sectPr>`;
  }

  const insertAtPos = new Map<number, string>();
  const addInsertion = (pos: number, chunk: string) => {
    insertAtPos.set(pos, (insertAtPos.get(pos) ?? '') + chunk);
  };
  if (pgSzXml) {
    if (existingPgSz) {
      sectPatches.push({ start: existingPgSz.start, end: existingPgSz.end, replacement: pgSzXml });
    } else {
      const anchor = sectRoot.children.find((c) => SECTPR_AFTER_PGSZ.has(c.name));
      addInsertion(anchor ? anchor.start : sectRoot.closeTagStart, pgSzXml);
    }
  }
  if (pgMarXml) {
    if (existingPgMar) {
      sectPatches.push({ start: existingPgMar.start, end: existingPgMar.end, replacement: pgMarXml });
    } else if (existingPgSz) {
      addInsertion(existingPgSz.end, pgMarXml);
    } else {
      const anchor = sectRoot.children.find((c) => SECTPR_AFTER_PGMAR.has(c.name));
      addInsertion(anchor ? anchor.start : sectRoot.closeTagStart, pgMarXml);
    }
  }
  if (pgNumXml) {
    if (existingPgNumType) {
      sectPatches.push({ start: existingPgNumType.start, end: existingPgNumType.end, replacement: pgNumXml });
    } else {
      const anchor = sectRoot.children.find((c) => SECTPR_AFTER_PGNUM.has(c.name));
      addInsertion(anchor ? anchor.start : sectRoot.closeTagStart, pgNumXml);
    }
  }
  if (colsXml) {
    if (existingCols) {
      sectPatches.push({ start: existingCols.start, end: existingCols.end, replacement: colsXml });
    } else {
      const anchor = sectRoot.children.find((c) => SECTPR_AFTER_COLS.has(c.name));
      addInsertion(anchor ? anchor.start : sectRoot.closeTagStart, colsXml);
    }
  }
  if (touchTitlePg) {
    if (patch.differentFirstPage) {
      if (!existingTitlePg) {
        const anchor = sectRoot.children.find((c) => SECTPR_AFTER_TITLEPG.has(c.name));
        addInsertion(anchor ? anchor.start : sectRoot.closeTagStart, '<w:titlePg/>');
      } else {
        sectPatches.push({ start: existingTitlePg.start, end: existingTitlePg.end, replacement: '<w:titlePg/>' });
      }
    } else if (existingTitlePg) {
      sectPatches.push({ start: existingTitlePg.start, end: existingTitlePg.end, replacement: '' });
    }
  }
  for (const [pos, chunk] of insertAtPos.entries()) {
    sectPatches.push({ start: pos, end: pos, replacement: chunk });
  }
  return applyXmlPatches(rawSectPr, sectPatches);
}

/**
 * Surgically updates document page size, orientation (<w:pgSz>), margins (<w:pgMar>),
 * columns (<w:cols>), page numbering (<w:pgNumType>), and <w:titlePg/> on either
 * a specific section, all sections, or the document's main body <w:sectPr>.
 */
export function patchPageSetup(
  xml: string,
  patch: Partial<PageSetup>,
  options?: { sectionIndex?: number; applyToAllSections?: boolean },
): { xml: string; changed: boolean } {
  const parsedDoc = parseXml(xml);
  if (!parsedDoc.root) return { xml, changed: false };
  const bodyEl = findChild(parsedDoc.root, 'w:body');
  if (!bodyEl) return { xml, changed: false };

  const allSectPrs: XmlElement[] = [];
  for (const child of bodyEl.children) {
    if (child.name === 'w:p') {
      const pPr = findChild(child, 'w:pPr');
      const pSect = pPr ? findChild(pPr, 'w:sectPr') : undefined;
      if (pSect) allSectPrs.push(pSect);
    }
  }
  const bodySectPr = findChild(bodyEl, 'w:sectPr');
  if (bodySectPr) allSectPrs.push(bodySectPr);

  if (allSectPrs.length === 0) {
    const created = patchSingleSectPrXml('<w:sectPr></w:sectPr>', patch);
    if (created === '<w:sectPr></w:sectPr>') return { xml, changed: false };
    const nextXml = bodyEl.selfClosing
      ? applyXmlPatches(xml, [
          { start: bodyEl.start, end: bodyEl.end, replacement: `<${bodyEl.name}${bodyEl.rawAttrs}>${created}</${bodyEl.name}>` },
        ])
      : applyXmlPatches(xml, [{ start: bodyEl.closeTagStart, end: bodyEl.closeTagStart, replacement: created }]);
    assertValidXml(nextXml);
    return { xml: nextXml, changed: true };
  }

  let targets: XmlElement[];
  if (options?.applyToAllSections) {
    targets = allSectPrs;
  } else if (options?.sectionIndex !== undefined && allSectPrs[options.sectionIndex]) {
    targets = [allSectPrs[options.sectionIndex]];
  } else {
    targets = [allSectPrs[allSectPrs.length - 1]];
  }

  const patches: XmlPatch[] = [];
  for (const sectEl of targets) {
    const raw = xml.slice(sectEl.start, sectEl.end);
    const updated = patchSingleSectPrXml(raw, patch);
    if (updated !== raw) {
      patches.push({ start: sectEl.start, end: sectEl.end, replacement: updated });
    }
  }
  if (patches.length === 0) return { xml, changed: false };

  const nextXml = applyXmlPatches(xml, patches);
  assertValidXml(nextXml);
  return { xml: nextXml, changed: true };
}

/**
 * Ensures the target <w:sectPr> (or body's main <w:sectPr>) contains a default
 * <w:footerReference w:type="default" r:id="..."/> pointing to `relId`.
 */
export function patchEnsureFooterReference(
  xml: string,
  relId: string,
  sectionIndex?: number,
): { xml: string; existingRelId?: string } {
  const parsedDoc = parseXml(xml);
  const bodyEl = parsedDoc.root ? findChild(parsedDoc.root, 'w:body') : undefined;
  if (!bodyEl) return { xml };

  const allSectPrs: XmlElement[] = [];
  for (const child of bodyEl.children) {
    if (child.name === 'w:p') {
      const pPr = findChild(child, 'w:pPr');
      const pSect = pPr ? findChild(pPr, 'w:sectPr') : undefined;
      if (pSect) allSectPrs.push(pSect);
    }
  }
  const bodySect = findChild(bodyEl, 'w:sectPr');
  if (bodySect) allSectPrs.push(bodySect);
  const targetSect =
    sectionIndex !== undefined && allSectPrs[sectionIndex]
      ? allSectPrs[sectionIndex]
      : allSectPrs[allSectPrs.length - 1];
  if (!targetSect) return { xml };

  const existingFooterRef = findChildren(targetSect, 'w:footerReference').find(
    (ref) => (getAttr(ref, 'type') ?? 'default').toLowerCase() === 'default',
  );
  if (existingFooterRef) {
    return { xml, existingRelId: getAttr(existingFooterRef, 'id') };
  }

  const tag = `<w:footerReference w:type="default" r:id="${escapeXmlAttr(relId)}"/>`;
  const nextXml = targetSect.selfClosing
    ? applyXmlPatches(xml, [{ start: targetSect.start, end: targetSect.end, replacement: `<w:sectPr>${tag}</w:sectPr>` }])
    : applyXmlPatches(xml, [{ start: targetSect.openTagEnd, end: targetSect.openTagEnd, replacement: tag }]);
  assertValidXml(nextXml);
  return { xml: nextXml };
}

/**
 * Builds or removes a genuine Word OOXML page-number paragraph (using native
 * <w:fldChar> PAGE / NUMPAGES fields) inside a footer XML part.
 */
export function patchFooterPageNumbers(
  footerXml: string,
  options: {
    enabled: boolean;
    position?: 'bottom-center' | 'bottom-right' | 'bottom-left';
    style?: 'number' | 'page-of-total' | 'zh-page-of-total';
  },
): { xml: string; changed: boolean } {
  const parsed = parseXml(footerXml);
  if (!parsed.root) return { xml: footerXml, changed: false };

  const isPageNumberParagraph = (pEl: XmlElement) => {
    const instrs = collectDescendants(pEl, (n) => n.name === 'w:instrText').map((n) => n.directText);
    const simpleInstrs = collectDescendants(pEl, (n) => n.name === 'w:fldSimple').map((n) => getAttr(n, 'instr') ?? '');
    return [...instrs, ...simpleInstrs].some((s) => /\bPAGE\b/i.test(s));
  };

  const pEls = findChildren(parsed.root, 'w:p');
  const existingPn = pEls.find(isPageNumberParagraph);

  if (!options.enabled) {
    if (!existingPn) return { xml: footerXml, changed: false };
    const replacement = pEls.length === 1 ? '<w:p/>' : '';
    const nextXml = applyXmlPatches(footerXml, [{ start: existingPn.start, end: existingPn.end, replacement }]);
    assertValidXml(nextXml);
    return { xml: nextXml, changed: true };
  }

  const align =
    options.position === 'bottom-left' ? 'left' : options.position === 'bottom-right' ? 'right' : 'center';
  const rPr = '<w:rPr><w:color w:val="64748B"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr>';
  const fieldRun = (field: 'PAGE' | 'NUMPAGES') =>
    `<w:r>${rPr}<w:fldChar w:fldCharType="begin"/></w:r>` +
    `<w:r>${rPr}<w:instrText xml:space="preserve"> ${field} </w:instrText></w:r>` +
    `<w:r>${rPr}<w:fldChar w:fldCharType="separate"/></w:r>` +
    `<w:r>${rPr}<w:t>1</w:t></w:r>` +
    `<w:r>${rPr}<w:fldChar w:fldCharType="end"/></w:r>`;

  let runsXml: string;
  if (options.style === 'zh-page-of-total') {
    runsXml =
      `<w:r>${rPr}<w:t xml:space="preserve">第 </w:t></w:r>` +
      fieldRun('PAGE') +
      `<w:r>${rPr}<w:t xml:space="preserve"> 页 / 共 </w:t></w:r>` +
      fieldRun('NUMPAGES') +
      `<w:r>${rPr}<w:t xml:space="preserve"> 页</w:t></w:r>`;
  } else if (options.style === 'page-of-total') {
    runsXml =
      fieldRun('PAGE') +
      `<w:r>${rPr}<w:t xml:space="preserve"> / </w:t></w:r>` +
      fieldRun('NUMPAGES');
  } else {
    runsXml = fieldRun('PAGE');
  }

  const newPXml = `<w:p><w:pPr><w:jc w:val="${align}"/></w:pPr>${runsXml}</w:p>`;
  let nextXml: string;
  if (existingPn) {
    nextXml = applyXmlPatches(footerXml, [{ start: existingPn.start, end: existingPn.end, replacement: newPXml }]);
  } else if (parsed.root.selfClosing) {
    nextXml = footerXml.replace(/\/>$/, `>${newPXml}</${parsed.root.name}>`);
  } else {
    nextXml = applyXmlPatches(footerXml, [
      { start: parsed.root.closeTagStart, end: parsed.root.closeTagStart, replacement: newPXml },
    ]);
  }
  assertValidXml(nextXml);
  return { xml: nextXml, changed: nextXml !== footerXml };
}

function buildRichRunXml(run: RichPasteRun, baseRPrXml: string): string {
  if (!run.text) return '';
  const hasFmt = run.format && Object.values(run.format).some((v) => v !== undefined);
  const rPrXml = hasFmt
    ? updateRPrXml(baseRPrXml || '<w:rPr></w:rPr>', run.format!)
    : baseRPrXml;
  const cleanRPr = rPrXml === '<w:rPr></w:rPr>' || rPrXml === '<w:rPr/>' ? '' : rPrXml;
  return `<w:r>${cleanRPr}${buildRunContentWithLineBreaks(run.text, 'w:t')}</w:r>`;
}

function buildRichRunsXml(runs: RichPasteRun[], baseRPrXml: string): string {
  return runs.map((r) => buildRichRunXml(r, baseRPrXml)).join('');
}

function spliceRunsIntoParagraph(
  xml: string,
  pEl: XmlElement,
  startOffset: number,
  endOffset: number,
  runsXml: string,
): string {
  const { slots, plainText } = collectEditableSlots(pEl, xml);
  const s = Math.max(0, Math.min(plainText.length, startOffset));
  const e = Math.max(s, Math.min(plainText.length, endOffset));

  if (slots.length === 0) {
    const patch: XmlPatch = pEl.selfClosing
      ? {
          start: pEl.start,
          end: pEl.end,
          replacement: `<${pEl.name}${pEl.rawAttrs}>${runsXml}</${pEl.name}>`,
        }
      : {
          start: pEl.closeTagStart,
          end: pEl.closeTagStart,
          replacement: runsXml,
        };
    const nextXml = applyXmlPatches(xml, [patch]);
    assertValidXml(nextXml);
    return nextXml;
  }

  const patches: XmlPatch[] = [];
  let inserted = false;

  for (const slot of slots) {
    const overlaps =
      e > s
        ? slot.charEnd > s && slot.charStart < e
        : s >= slot.charStart && s <= slot.charEnd && !inserted;
    if (!overlaps) continue;

    const rEl = slot.rEl;
    const isDirectCleanRun =
      pEl.children.includes(rEl) &&
      rEl.children.every((c) => c.name === 'w:rPr' || c.name === 'w:t');

    const localStart = Math.max(0, Math.min(slot.text.length, s - slot.charStart));
    const localEnd = Math.max(localStart, Math.min(slot.text.length, e - slot.charStart));
    const before = slot.text.slice(0, localStart);
    const after = slot.text.slice(localEnd);

    if (isDirectCleanRun) {
      const pieces: string[] = [];
      if (before) pieces.push(`<w:r>${slot.rPrXml}${buildRunContentWithLineBreaks(before, 'w:t')}</w:r>`);
      if (!inserted) {
        pieces.push(runsXml);
        inserted = true;
      }
      if (after) pieces.push(`<w:r>${slot.rPrXml}${buildRunContentWithLineBreaks(after, 'w:t')}</w:r>`);
      patches.push({ start: rEl.start, end: rEl.end, replacement: pieces.join('') });
    } else {
      // Fallback for runs inside hyperlinks/ins/drawings: trim selected text and insert runs after run
      patches.push({
        start: slot.tEl.start,
        end: slot.tEl.end,
        replacement: buildRunContentWithLineBreaks(before + after, 'w:t'),
      });
      if (!inserted) {
        const anchorEnd = pEl.children.includes(rEl) ? rEl.end : pEl.closeTagStart;
        patches.push({ start: anchorEnd, end: anchorEnd, replacement: runsXml });
        inserted = true;
      }
    }
  }

  if (!inserted) {
    patches.push({ start: pEl.closeTagStart, end: pEl.closeTagStart, replacement: runsXml });
  }

  const nextXml = applyXmlPatches(xml, patches);
  assertValidXml(nextXml);
  return nextXml;
}

/**
 * Surgically pastes one or more formatted rich-text paragraphs at [offset, endOffset)
 * inside a target paragraph, preserving untouched runs, equations, images, and
 * emitting valid Word OOXML <w:p> / <w:r> / <w:rPr> elements.
 */
export function patchPasteRichContent(
  xml: string,
  pEl: XmlElement,
  offset: number,
  endOffset: number | undefined,
  paragraphs: RichPasteParagraph[],
  allowMultiParagraph = true,
): { xml: string; addedParagraphs: number; focusOffset: number; insertedSummary: string } {
  const validParas = paragraphs
    .map((p) => ({ ...p, runs: p.runs.filter((r) => r.text.length > 0) }))
    .filter((p) => p.runs.length > 0 || paragraphs.length > 1);
  if (validParas.length === 0) {
    return { xml, addedParagraphs: 0, focusOffset: offset, insertedSummary: '' };
  }

  const baseRPrXml = getParagraphDefaultRPrXml(pEl, xml);
  const s = Math.max(0, offset);
  const e = endOffset !== undefined ? Math.max(s, endOffset) : s;

  if (validParas.length === 1 || !allowMultiParagraph) {
    const mergedRuns: RichPasteRun[] = [];
    validParas.forEach((p, idx) => {
      if (idx > 0) mergedRuns.push({ text: '\n' });
      mergedRuns.push(...p.runs);
    });
    const runsXml = buildRichRunsXml(mergedRuns, baseRPrXml);
    const nextXml = spliceRunsIntoParagraph(xml, pEl, s, e, runsXml);
    const plainInserted = mergedRuns.map((r) => r.text).join('');
    return {
      xml: nextXml,
      addedParagraphs: 0,
      focusOffset: s + plainInserted.length,
      insertedSummary: plainInserted.slice(0, 40),
    };
  }

  // Multi-paragraph rich paste:
  // 1) Remove any selected range [s, e)
  let workXml = xml;
  if (e > s) {
    workXml = spliceRunsIntoParagraph(workXml, pEl, s, e, '');
  }
  const reparsedAfterTrim = parseXml(workXml);
  if (!reparsedAfterTrim.root) throw new Error('Failed to reparse XML during rich paste');
  // Re-locate pEl by its start offset (identical because splice only mutates inside pEl)
  const trimmedPEl = collectDescendants(
    reparsedAfterTrim.root,
    (n) => n.name === 'w:p' && n.start === pEl.start,
  )[0];
  if (!trimmedPEl) throw new Error('Target paragraph not found during rich paste');

  // 2) Split trimmedPEl at offset s into leftHalf + rightHalf
  const splitRes = patchSplitParagraph(workXml, trimmedPEl, s);
  workXml = splitRes.xml;

  // Locate leftHalf (at pEl.start) and rightHalf (immediately following sibling <w:p>)
  const parsedSplit = parseXml(workXml);
  if (!parsedSplit.root) throw new Error('Failed to reparse XML after split');
  const leftP = collectDescendants(
    parsedSplit.root,
    (n) => n.name === 'w:p' && n.start === pEl.start,
  )[0];
  if (!leftP) throw new Error('Left split paragraph missing');
  const rightP = collectDescendants(
    parsedSplit.root,
    (n) => n.name === 'w:p' && n.start >= leftP.end,
  )[0];
  if (!rightP) throw new Error('Right split paragraph missing');

  const firstRunsXml = buildRichRunsXml(validParas[0].runs, baseRPrXml);
  const lastPara = validParas[validParas.length - 1];
  const lastRunsXml = buildRichRunsXml(lastPara.runs, baseRPrXml);
  const lastFocusOffset = lastPara.runs.map((r) => r.text).join('').length;

  // Build clean middle paragraphs inheriting base paragraph layout + pasted heading/alignment
  const basePPr = findChild(leftP, 'w:pPr');
  const basePPrXml = basePPr ? workXml.slice(basePPr.start, basePPr.end) : '';
  const buildStyledParaXml = (para: RichPasteParagraph): string => {
    let paraXml = `<w:p>${basePPrXml}${buildRichRunsXml(para.runs, baseRPrXml)}</w:p>`;
    if (para.align !== undefined || (para.headingLevel !== undefined && para.headingLevel > 0)) {
      const parsedOne = parseXml(paraXml);
      if (parsedOne.root) {
        paraXml = patchParagraphLayout(paraXml, parsedOne.root, {
          align: para.align,
          headingLevel: para.headingLevel,
        }).xml;
      }
    }
    return paraXml;
  };
  const middleParasXml = validParas.slice(1, -1).map(buildStyledParaXml).join('');

  const finalPatches: XmlPatch[] = [];
  if (firstRunsXml) {
    if (leftP.selfClosing) {
      finalPatches.push({
        start: leftP.start,
        end: leftP.end,
        replacement: `<${leftP.name}${leftP.rawAttrs}>${firstRunsXml}</${leftP.name}>`,
      });
    } else {
      finalPatches.push({
        start: leftP.closeTagStart,
        end: leftP.closeTagStart,
        replacement: firstRunsXml,
      });
    }
  }
  if (middleParasXml) {
    finalPatches.push({ start: leftP.end, end: leftP.end, replacement: middleParasXml });
  }
  if (lastRunsXml) {
    const rightPPr = findChild(rightP, 'w:pPr');
    const insertAt = rightPPr ? rightPPr.end : rightP.openTagEnd;
    if (rightP.selfClosing) {
      finalPatches.push({
        start: rightP.start,
        end: rightP.end,
        replacement: `<${rightP.name}${rightP.rawAttrs}>${lastRunsXml}</${rightP.name}>`,
      });
    } else {
      finalPatches.push({ start: insertAt, end: insertAt, replacement: lastRunsXml });
    }
  }

  const nextXml = applyXmlPatches(workXml, finalPatches);
  assertValidXml(nextXml);
  const summary = validParas.map((p) => p.runs.map((r) => r.text).join('')).join(' / ').slice(0, 48);
  return {
    xml: nextXml,
    addedParagraphs: validParas.length - 1,
    focusOffset: lastFocusOffset,
    insertedSummary: summary,
  };
}

/**
 * Splits a single standalone <w:p> XML string into its left and right paragraph XMLs
 * using our battle-tested `patchSplitParagraph` (preserving all run styles, images,
 * equations, hyperlinks, bookmarks, and comments).
 */
function splitStandaloneParagraphXml(
  paraXml: string,
  offset: number,
): { leftXml: string; rightXml: string } {
  const wrappedIn = `<w:body>${paraXml}</w:body>`;
  const parsed = parseXml(wrappedIn);
  const pEl = parsed.root?.children[0];
  if (!pEl) throw new Error('Invalid paragraph XML');
  const slots = collectEditableSlots(pEl, wrappedIn);
  const clamped = Math.max(0, Math.min(slots.plainText.length, offset));
  const res = patchSplitParagraph(wrappedIn, pEl, clamped);
  const parsedOut = parseXml(res.xml);
  if (!parsedOut.root || parsedOut.root.children.length < 2) {
    throw new Error('Unexpected split result for standalone paragraph');
  }
  const leftEl = parsedOut.root.children[0];
  const rightEl = parsedOut.root.children[1];
  return {
    leftXml: res.xml.slice(leftEl.start, leftEl.end),
    rightXml: res.xml.slice(rightEl.start, rightEl.end),
  };
}

function extractParagraphInnerContent(paraXml: string): string {
  const parsed = parseXml(paraXml);
  const el = parsed.root;
  if (!el || el.selfClosing) return '';
  const pPr = findChild(el, 'w:pPr');
  const innerStart = pPr ? pPr.end : el.openTagEnd;
  return paraXml.slice(innerStart, el.closeTagStart);
}

function appendContentToParagraph(paraXml: string, extraInnerXml: string): string {
  if (!extraInnerXml) return paraXml;
  const parsed = parseXml(paraXml);
  const el = parsed.root;
  if (!el) return paraXml;
  if (el.selfClosing) {
    return `<${el.name}${el.rawAttrs}>${extraInnerXml}</${el.name}>`;
  }
  return paraXml.slice(0, el.closeTagStart) + extraInnerXml + paraXml.slice(el.closeTagStart);
}

/**
 * Surgically deletes (or replaces) a selection spanning from `(startEl, startOffset)`
 * through `(endEl, endOffset)` across multiple body paragraphs in one atomic patch.
 * Preserves all surviving run styles, images, equations, tables, and <w:sectPr> shells.
 */
export function patchDeleteMultiParagraphRange(
  xml: string,
  startEl: XmlElement,
  startOffset: number,
  endEl: XmlElement,
  endOffset: number,
  replacementText?: string,
): { xml: string; focusOffset: number; deletedParagraphs: number } {
  if (startEl.start === endEl.start) {
    const s = Math.max(0, Math.min(startOffset, endOffset));
    const e = Math.max(startOffset, endOffset);
    const baseRPrXml = getParagraphDefaultRPrXml(startEl, xml);
    const replXml = replacementText ? buildRichRunsXml([{ text: replacementText }], baseRPrXml) : '';
    const nextXml = spliceRunsIntoParagraph(xml, startEl, s, e, replXml);
    return {
      xml: nextXml,
      focusOffset: s + (replacementText?.length ?? 0),
      deletedParagraphs: 0,
    };
  }

  let firstEl = startEl;
  let firstOff = startOffset;
  let lastEl = endEl;
  let lastOff = endOffset;
  if (firstEl.start > lastEl.start) {
    [firstEl, lastEl] = [lastEl, firstEl];
    [firstOff, lastOff] = [lastOff, firstOff];
  }

  const parsedDoc = parseXml(xml);
  const bodyEl = parsedDoc.root ? findChild(parsedDoc.root, 'w:body') : undefined;
  if (!bodyEl) throw new Error('Missing w:body');

  const firstIdx = bodyEl.children.findIndex((c) => c.start === firstEl.start);
  const lastIdx = bodyEl.children.findIndex((c) => c.start === lastEl.start);
  if (firstIdx === -1 || lastIdx === -1 || lastIdx <= firstIdx) {
    throw new Error('仅支持在正文段落之间进行跨段删除');
  }

  const between = bodyEl.children.slice(firstIdx + 1, lastIdx);
  const hasSectPr = (el: XmlElement) => {
    const pPr = findChild(el, 'w:pPr');
    return Boolean(pPr && findChild(pPr, 'w:sectPr'));
  };

  const firstHasSectPr = hasSectPr(firstEl);
  const lastHasSectPr = hasSectPr(lastEl);
  const hasBarrier =
    firstHasSectPr || between.some((el) => el.name !== 'w:p' || hasSectPr(el));

  const firstPXml = xml.slice(firstEl.start, firstEl.end);
  const lastPXml = xml.slice(lastEl.start, lastEl.end);
  const baseRPrXml = getParagraphDefaultRPrXml(firstEl, xml);
  const replRunsXml = replacementText
    ? buildRichRunsXml([{ text: replacementText }], baseRPrXml)
    : '';

  const { leftXml: rawLeftXml } = splitStandaloneParagraphXml(firstPXml, firstOff);
  const { rightXml: rawRightXml } = splitStandaloneParagraphXml(lastPXml, lastOff);

  const patches: XmlPatch[] = [];
  let deletedParagraphs = 0;

  if (!hasBarrier) {
    const rightInner = extractParagraphInnerContent(rawRightXml);
    const mergedFirstXml = appendContentToParagraph(rawLeftXml, replRunsXml + rightInner);
    patches.push({ start: firstEl.start, end: firstEl.end, replacement: mergedFirstXml });

    for (const mid of between) {
      patches.push({ start: mid.start, end: mid.end, replacement: '' });
      deletedParagraphs++;
    }

    if (lastHasSectPr) {
      const lastPPr = findChild(lastEl, 'w:pPr')!;
      patches.push({
        start: lastEl.start,
        end: lastEl.end,
        replacement: `<w:p>${xml.slice(lastPPr.start, lastPPr.end)}</w:p>`,
      });
    } else {
      patches.push({ start: lastEl.start, end: lastEl.end, replacement: '' });
      deletedParagraphs++;
    }
  } else {
    // Preserve any <w:sectPr> on firstEl and any <w:tbl> / <w:sectPr> barriers in between
    let nextFirstXml = appendContentToParagraph(rawLeftXml, replRunsXml);
    if (firstHasSectPr) {
      const firstPPr = findChild(firstEl, 'w:pPr')!;
      const leftInner = extractParagraphInnerContent(nextFirstXml);
      nextFirstXml = `<w:p>${xml.slice(firstPPr.start, firstPPr.end)}${leftInner}</w:p>`;
    }
    patches.push({ start: firstEl.start, end: firstEl.end, replacement: nextFirstXml });

    for (const mid of between) {
      if (mid.name !== 'w:p') continue; // Never touch tables or other structural blocks
      if (hasSectPr(mid)) {
        const midPPr = findChild(mid, 'w:pPr')!;
        patches.push({
          start: mid.start,
          end: mid.end,
          replacement: `<w:p>${xml.slice(midPPr.start, midPPr.end)}</w:p>`,
        });
      } else {
        patches.push({ start: mid.start, end: mid.end, replacement: '' });
        deletedParagraphs++;
      }
    }

    let nextLastXml = rawRightXml;
    if (lastHasSectPr) {
      const lastPPr = findChild(lastEl, 'w:pPr')!;
      const rightInner = extractParagraphInnerContent(rawRightXml);
      nextLastXml = `<w:p>${xml.slice(lastPPr.start, lastPPr.end)}${rightInner}</w:p>`;
    }
    patches.push({ start: lastEl.start, end: lastEl.end, replacement: nextLastXml });
  }

  const nextXml = applyXmlPatches(xml, patches);
  assertValidXml(nextXml);
  return {
    xml: nextXml,
    focusOffset: Math.max(0, firstOff) + (replacementText?.length ?? 0),
    deletedParagraphs,
  };
}

function findNextBookmarkId(xml: string): number {
  let maxId = 0;
  const re = /<w:bookmarkStart\b[^>]*\bw:id\s*=\s*["'](\d+)["']/g;
  let m: RegExpExecArray | null;
  while ((m = re.exec(xml))) {
    const id = Number.parseInt(m[1], 10);
    if (Number.isFinite(id) && id > maxId) maxId = id;
  }
  return maxId + 1;
}

/**
 * Ensures `pEl` has a Word bookmark (<w:bookmarkStart>/<w:bookmarkEnd>). Reuses
 * any existing non-_GoBack bookmark so repeated TOC updates remain idempotent.
 */
export function patchEnsureParagraphBookmark(
  xml: string,
  pEl: XmlElement,
  preferredName: string,
): { xml: string; bookmarkName: string } {
  const existing = collectDescendants(pEl, (n) => n.name === 'w:bookmarkStart').find((bm) => {
    const name = getAttr(bm, 'name');
    return Boolean(name && name !== '_GoBack');
  });
  if (existing) {
    return { xml, bookmarkName: getAttr(existing, 'name')! };
  }
  const bmId = findNextBookmarkId(xml);
  const safeName = preferredName.replace(/[^A-Za-z0-9_]/g, '_').slice(0, 38) || `_Ref_${bmId}`;
  const startTag = `<w:bookmarkStart w:id="${bmId}" w:name="${escapeXmlAttr(safeName)}"/>`;
  const endTag = `<w:bookmarkEnd w:id="${bmId}"/>`;
  if (pEl.selfClosing) {
    const nextXml = applyXmlPatches(xml, [
      { start: pEl.start, end: pEl.end, replacement: `<${pEl.name}${pEl.rawAttrs}>${startTag}${endTag}</${pEl.name}>` },
    ]);
    assertValidXml(nextXml);
    return { xml: nextXml, bookmarkName: safeName };
  }
  const pPr = findChild(pEl, 'w:pPr');
  const startPos = pPr ? pPr.end : pEl.openTagEnd;
  const nextXml = applyXmlPatches(xml, [
    { start: startPos, end: startPos, replacement: startTag },
    { start: pEl.closeTagStart, end: pEl.closeTagStart, replacement: endTag },
  ]);
  assertValidXml(nextXml);
  return { xml: nextXml, bookmarkName: safeName };
}

/**
 * Inserts or updates a genuine Word Table of Contents (<w:sdt> gallery="Table of Contents")
 * containing clickable internal bookmark hyperlinks and standard TOC field instructions.
 */
export function patchInsertOrUpdateToc(
  xml: string,
  entries: Array<{ level: number; text: string; bookmarkName: string; pageLabel: string }>,
  options: { title: string; maxLevel: number; insertAfterEl?: XmlElement },
): { xml: string; updatedExisting: boolean } {
  const parsed = parseXml(xml);
  const bodyEl = parsed.root ? findChild(parsed.root, 'w:body') : undefined;
  if (!bodyEl) throw new Error('Missing w:body');

  const existingTocSdt = findChildren(bodyEl, 'w:sdt').find((sdt) => {
    const sdtPr = findChild(sdt, 'w:sdtPr');
    const gallery = sdtPr ? collectDescendants(sdtPr, (n) => n.name === 'w:docPartGallery')[0] : undefined;
    return Boolean(gallery && /table of contents/i.test(getAttr(gallery, 'val') ?? ''));
  });

  const titleP =
    `<w:p><w:pPr><w:jc w:val="center"/><w:spacing w:before="120" w:after="160"/></w:pPr>` +
    `<w:r><w:rPr><w:b/><w:sz w:val="28"/><w:szCs w:val="28"/><w:color w:val="1E293B"/></w:rPr>` +
    `${buildTextTag('w:t', options.title)}</w:r></w:p>`;

  const entryPs = entries.map((entry, idx) => {
    const indentTwips = Math.max(0, (entry.level - 1) * 320);
    const boldTag = entry.level === 1 ? '<w:b/>' : '';
    const fieldStart =
      idx === 0
        ? `<w:r><w:fldChar w:fldCharType="begin"/></w:r>` +
          `<w:r><w:instrText xml:space="preserve"> TOC \\o "1-${options.maxLevel}" \\h \\z \\u </w:instrText></w:r>` +
          `<w:r><w:fldChar w:fldCharType="separate"/></w:r>`
        : '';
    const fieldEnd = idx === entries.length - 1 ? `<w:r><w:fldChar w:fldCharType="end"/></w:r>` : '';
    const linkRun =
      `<w:hyperlink w:anchor="${escapeXmlAttr(entry.bookmarkName)}" w:history="1">` +
      `<w:r><w:rPr>${boldTag}<w:sz w:val="21"/><w:szCs w:val="21"/><w:color w:val="1D4ED8"/></w:rPr>` +
      `${buildTextTag('w:t', entry.text)}</w:r>` +
      `<w:r><w:rPr><w:sz w:val="19"/><w:szCs w:val="19"/><w:color w:val="94A3B8"/></w:rPr>` +
      `${buildTextTag('w:t', `  ······  ${entry.pageLabel}`)}</w:r>` +
      `</w:hyperlink>`;
    return `<w:p><w:pPr><w:ind w:left="${indentTwips}"/><w:spacing w:before="40" w:after="60"/></w:pPr>${fieldStart}${linkRun}${fieldEnd}</w:p>`;
  });

  const emptyHint =
    entries.length === 0
      ? `<w:p><w:r><w:rPr><w:color w:val="64748B"/><w:sz w:val="20"/></w:rPr><w:t>（当前文档暂无标题 1–${options.maxLevel}，请先为章节设置标题样式后更新目录）</w:t></w:r></w:p>`
      : '';

  const tocXml =
    `<w:sdt><w:sdtPr><w:docPartObj><w:docPartGallery w:val="Table of Contents"/><w:docPartUnique/></w:docPartObj></w:sdtPr>` +
    `<w:sdtContent>${titleP}${entryPs.join('')}${emptyHint}</w:sdtContent></w:sdt>`;

  let nextXml: string;
  if (existingTocSdt) {
    nextXml = applyXmlPatches(xml, [{ start: existingTocSdt.start, end: existingTocSdt.end, replacement: tocXml }]);
  } else if (options.insertAfterEl) {
    nextXml = applyXmlPatches(xml, [{ start: options.insertAfterEl.end, end: options.insertAfterEl.end, replacement: tocXml }]);
  } else {
    const insertPos = bodyEl.openTagEnd;
    nextXml = applyXmlPatches(xml, [{ start: insertPos, end: insertPos, replacement: tocXml }]);
  }
  assertValidXml(nextXml);
  return { xml: nextXml, updatedExisting: Boolean(existingTocSdt) };
}

/**
 * Inserts a Word native Figure / Table caption (<w:fldChar> SEQ Figure / Table)
 * wrapped in a bookmark so cross-references can link directly to it.
 */
export function patchInsertCaptionAfter(
  xml: string,
  refEl: XmlElement,
  kind: 'figure' | 'table',
  seqNum: number,
  title: string,
): { xml: string; bookmarkName: string; captionLabel: string } {
  const bmId = findNextBookmarkId(xml);
  const prefix = kind === 'figure' ? '图' : '表';
  const seqField = kind === 'figure' ? 'Figure' : 'Table';
  const bmName = `_Ref_Caption_${seqField}_${bmId}`;
  const cleanTitle = title.trim();
  const captionLabel = cleanTitle ? `${prefix} ${seqNum} ${cleanTitle}` : `${prefix} ${seqNum}`;
  const rPr = '<w:rPr><w:b/><w:sz w:val="20"/><w:szCs w:val="20"/><w:color w:val="334155"/></w:rPr>';
  const titleRPr = '<w:rPr><w:sz w:val="20"/><w:szCs w:val="20"/><w:color w:val="334155"/></w:rPr>';

  const captionXml =
    `<w:p><w:pPr><w:jc w:val="center"/><w:spacing w:before="80" w:after="120"/></w:pPr>` +
    `<w:bookmarkStart w:id="${bmId}" w:name="${bmName}"/>` +
    `<w:r>${rPr}${buildTextTag('w:t', `${prefix} `)}</w:r>` +
    `<w:r>${rPr}<w:fldChar w:fldCharType="begin"/></w:r>` +
    `<w:r>${rPr}<w:instrText xml:space="preserve"> SEQ ${seqField} \\* ARABIC </w:instrText></w:r>` +
    `<w:r>${rPr}<w:fldChar w:fldCharType="separate"/></w:r>` +
    `<w:r>${rPr}<w:t>${seqNum}</w:t></w:r>` +
    `<w:r>${rPr}<w:fldChar w:fldCharType="end"/></w:r>` +
    (cleanTitle ? `<w:r>${titleRPr}${buildTextTag('w:t', ` ${cleanTitle}`)}</w:r>` : '') +
    `<w:bookmarkEnd w:id="${bmId}"/></w:p>`;

  const nextXml = applyXmlPatches(xml, [{ start: refEl.end, end: refEl.end, replacement: captionXml }]);
  assertValidXml(nextXml);
  return { xml: nextXml, bookmarkName: bmName, captionLabel };
}

/**
 * Surgically inserts a clickable Word native cross-reference (<w:hyperlink w:anchor>
 * + REF field) into `pEl`.
 */
export function patchInsertCrossReferenceInParagraph(
  xml: string,
  pEl: XmlElement,
  bookmarkName: string,
  displayText: string,
): { xml: string } {
  const rPr = '<w:rPr><w:color w:val="2563EB"/><w:u w:val="single"/></w:rPr>';
  const refXml =
    `<w:hyperlink w:anchor="${escapeXmlAttr(bookmarkName)}" w:history="1">` +
    `<w:r>${rPr}<w:fldChar w:fldCharType="begin"/></w:r>` +
    `<w:r>${rPr}<w:instrText xml:space="preserve"> REF ${escapeXmlText(bookmarkName)} \\h </w:instrText></w:r>` +
    `<w:r>${rPr}<w:fldChar w:fldCharType="separate"/></w:r>` +
    `<w:r>${rPr}${buildTextTag('w:t', displayText)}</w:r>` +
    `<w:r>${rPr}<w:fldChar w:fldCharType="end"/></w:r>` +
    `</w:hyperlink>`;

  const nextXml = pEl.selfClosing
    ? applyXmlPatches(xml, [
        { start: pEl.start, end: pEl.end, replacement: `<${pEl.name}${pEl.rawAttrs}>${refXml}</${pEl.name}>` },
      ])
    : applyXmlPatches(xml, [{ start: pEl.closeTagStart, end: pEl.closeTagStart, replacement: refXml }]);
  assertValidXml(nextXml);
  return { xml: nextXml };
}

/**
 * Sets or clears multi-level heading numbering (<w:numPr><w:ilvl/><w:numId/></w:numPr>)
 * on a paragraph's <w:pPr> in valid OOXML order.
 */
export function patchParagraphNumPr(
  xml: string,
  pEl: XmlElement,
  numPr: { numId: string; ilvl: number } | null,
): { xml: string; changed: boolean } {
  const pPr = findChild(pEl, 'w:pPr');
  const existingNumPr = pPr ? findChild(pPr, 'w:numPr') : undefined;
  const newTag = numPr
    ? `<w:numPr><w:ilvl w:val="${Math.max(0, Math.min(8, numPr.ilvl))}"/><w:numId w:val="${escapeXmlAttr(numPr.numId)}"/></w:numPr>`
    : '';

  if (!numPr && !existingNumPr) return { xml, changed: false };
  if (existingNumPr) {
    const nextXml = applyXmlPatches(xml, [
      { start: existingNumPr.start, end: existingNumPr.end, replacement: newTag },
    ]);
    assertValidXml(nextXml);
    return { xml: nextXml, changed: nextXml !== xml };
  }
  if (pPr) {
    const pStyle = findChild(pPr, 'w:pStyle');
    const insertPos = pStyle ? pStyle.end : pPr.openTagEnd;
    const nextXml = pPr.selfClosing
      ? applyXmlPatches(xml, [{ start: pPr.start, end: pPr.end, replacement: `<w:pPr>${newTag}</w:pPr>` }])
      : applyXmlPatches(xml, [{ start: insertPos, end: insertPos, replacement: newTag }]);
    assertValidXml(nextXml);
    return { xml: nextXml, changed: true };
  }
  const nextXml = pEl.selfClosing
    ? applyXmlPatches(xml, [
        { start: pEl.start, end: pEl.end, replacement: `<${pEl.name}${pEl.rawAttrs}><w:pPr>${newTag}</w:pPr></${pEl.name}>` },
      ])
    : applyXmlPatches(xml, [{ start: pEl.openTagEnd, end: pEl.openTagEnd, replacement: `<w:pPr>${newTag}</w:pPr>` }]);
  assertValidXml(nextXml);
  return { xml: nextXml, changed: true };
}

/**
 * Surgically accepts or rejects a single tracked revision (<w:ins> or <w:del>)
 * identified by `revisionId`, leaving every other revision untouched.
 */
export function patchResolveSingleTrackChange(
  xml: string,
  revisionId: string,
  action: 'accept' | 'reject',
): { xml: string; changed: boolean } {
  const parsed = parseXml(xml);
  if (!parsed.root) return { xml, changed: false };
  const matches = collectDescendants(
    parsed.root,
    (n) => (n.name === 'w:ins' || n.name === 'w:del') && getAttr(n, 'id') === revisionId,
  );
  if (matches.length === 0) return { xml, changed: false };

  // Filter out any nested match inside an already-matched outer revision
  const topMatches = matches.filter(
    (m) => !matches.some((other) => other !== m && other.start <= m.start && other.end >= m.end),
  );

  const patches: XmlPatch[] = [];
  for (const el of topMatches) {
    const inner = el.selfClosing ? '' : xml.slice(el.openTagEnd, el.closeTagStart);
    if (el.name === 'w:ins') {
      patches.push({
        start: el.start,
        end: el.end,
        replacement: action === 'accept' ? inner : '',
      });
    } else {
      // w:del
      const restored = inner
        .replace(/<w:delText(\s[^>]*)?>/g, '<w:t$1>')
        .replace(/<\/w:delText>/g, '</w:t>');
      patches.push({
        start: el.start,
        end: el.end,
        replacement: action === 'accept' ? '' : restored,
      });
    }
  }

  const nextXml = applyXmlPatches(xml, patches);
  assertValidXml(nextXml);
  return { xml: nextXml, changed: nextXml !== xml };
}

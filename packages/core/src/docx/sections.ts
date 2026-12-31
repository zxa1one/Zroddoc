import type { DocxDocumentModel, SectionLayoutInfo } from '../types.js';

/** Tables and their paragraph targets share the paper of their containing section. */
export function sectionForTarget(doc: DocxDocumentModel, id?: string | null): SectionLayoutInfo | undefined {
  const part = /^(?:hdr|ftr):([^:]+):/.exec(id ?? '');
  if (part) {
    const path = 'word/' + part[1];
    return doc.sections.find(s => [
      s.headerPartPath, s.footerPartPath, s.firstHeaderPartPath, s.firstFooterPartPath,
      s.evenHeaderPartPath, s.evenFooterPartPath,
    ].includes(path));
  }
  const blockId = id?.split(':r:')[0];
  const index = doc.blocks.findIndex(b => b.id === blockId);
  return doc.sections.find(s => index >= s.startBlockIndex && index <= s.endBlockIndex);
}

export function textWidthPt(doc: DocxDocumentModel, id?: string | null) {
  const page = sectionForTarget(doc, id)?.pageSetup ?? doc.pageSetup;
  const cols = Math.max(1, page.columnCount ?? 1);
  const width = page.widthPt - page.marginLeftPt - page.marginRightPt;
  return Math.max(12, (width - (cols - 1) * (page.columnSpacePt ?? 36)) / cols);
}

export function pageStoryPath(section: SectionLayoutInfo, kind: 'header' | 'footer', first: boolean, page: number) {
  const header = kind === 'header';
  if (first && section.pageSetup.differentFirstPage) {
    return header ? section.firstHeaderPartPath : section.firstFooterPartPath;
  }
  if (section.evenAndOddHeaders && page % 2 === 0) {
    return header ? section.evenHeaderPartPath : section.evenFooterPartPath;
  }
  return header ? section.headerPartPath : section.footerPartPath;
}

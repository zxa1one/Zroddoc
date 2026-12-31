export { sectionForTarget, textWidthPt, pageStoryPath } from './docx/sections.js';
export * from './types.js';
export { IntactDocxSession, type SessionOptions } from './docx/session.js';
export { createSampleDocx } from './docx/sample.js';
export { createBlankDocx, createNewDocx, type DocxTemplateKind } from './docx/templates.js';
export { renderOmmlToHtml } from './docx/omml.js';
export { WINDOWS_STANDARD_FONTS, formatPageNumberValue } from './docx/styles.js';
export {
  parseXml,
  validateXmlWellFormed,
  applyXmlPatches,
  escapeXmlText,
  unescapeXml,
  type XmlElement,
  type XmlPatch,
} from './xml/surgicalXml.js';
export { sha256Hex } from './utils/sha256.js';

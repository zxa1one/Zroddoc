import { describe, expect, it } from 'vitest';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { createNewDocx, IntactDocxSession, type ParagraphBlock, type TableBlock } from '../src/index.js';

function fromDocXml(body: string, stylesExtra = '') {
  const entries = unzipSync(createNewDocx('blank'));
  const docXml = strFromU8(entries['word/document.xml']).replace(
    /<w:body>[\s\S]*?<\/w:body>/,
    () => `<w:body>${body}</w:body>`,
  );
  entries['word/document.xml'] = strToU8(docXml);
  if (stylesExtra) {
    const stylesXml = strFromU8(entries['word/styles.xml']).replace(
      /<\/w:styles>/,
      () => `${stylesExtra}</w:styles>`,
    );
    entries['word/styles.xml'] = strToU8(stylesXml);
  }
  return IntactDocxSession.fromBuffer(zipSync(entries));
}

describe('page setup, flow breaks, and table grid parsing', () => {
  it('parses landscape orientation even when generator omits swapping w and h', () => {
    const session = fromDocXml(
      '<w:p><w:r><w:t>横向页面</w:t></w:r></w:p>' +
        '<w:sectPr><w:pgSz w:w="11906" w:h="16838" w:orient="landscape"/><w:pgMar w:top="1440" w:right="1800" w:bottom="1440" w:left="1800"/></w:sectPr>',
    );
    const { pageSetup } = session.getDocument();
    expect(pageSetup.orientation).toBe('landscape');
    expect(pageSetup.widthPt).toBeCloseTo(841.9, 1);
    expect(pageSetup.heightPt).toBeCloseTo(595.3, 1);
  });

  it('interprets negative exact pgMar margins using absolute distances', () => {
    const session = fromDocXml(
      '<w:p><w:r><w:t>固定边距</w:t></w:r></w:p>' +
        '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="-1440" w:right="1200" w:bottom="-1800" w:left="1200"/></w:sectPr>',
    );
    const { pageSetup } = session.getDocument();
    expect(pageSetup.marginTopPt).toBe(72);
    expect(pageSetup.marginBottomPt).toBe(90);
    expect(pageSetup.marginLeftPt).toBe(60);
    expect(pageSetup.marginRightPt).toBe(60);
  });

  it('inherits keepNext, keepLines, and widowControl from styles and direct pPr', () => {
    const session = fromDocXml(
      '<w:p><w:pPr><w:pStyle w:val="KeepHeading"/></w:pPr><w:r><w:t>标题</w:t></w:r></w:p>' +
        '<w:p><w:pPr><w:keepLines/><w:widowControl w:val="0"/></w:pPr><w:r><w:t>正文</w:t></w:r></w:p>' +
        '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>',
      '<w:style w:type="paragraph" w:styleId="KeepHeading"><w:name w:val="KeepHeading"/><w:pPr><w:keepNext/></w:pPr></w:style>',
    );
    const [p0, p1] = session.getDocument().blocks as ParagraphBlock[];
    expect(p0.keepNext).toBe(true);
    expect(p0.keepLines).toBeUndefined();
    expect(p1.keepLines).toBe(true);
    expect(p1.widowControl).toBe(false);
  });

  it('distinguishes next-page section breaks from continuous section breaks', () => {
    const session = fromDocXml(
      '<w:p><w:pPr><w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:pPr><w:r><w:t>第一节</w:t></w:r></w:p>' +
        '<w:p><w:pPr><w:sectPr><w:type w:val="continuous"/></w:sectPr></w:pPr><w:r><w:t>连续节</w:t></w:r></w:p>' +
        '<w:p><w:r><w:t>末节</w:t></w:r></w:p>' +
        '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>',
    );
    const [p0, p1, p2] = session.getDocument().blocks as ParagraphBlock[];
    expect(p0.hasSectionBreak).toBe(true);
    // w:type describes the start of the following section, not the end of this one.
    expect(p0.sectionBreakNextPage).toBeUndefined();
    expect(p1.hasSectionBreak).toBe(true);
    expect(p1.sectionBreakNextPage).toBe(true);
    expect(p2.hasSectionBreak).toBe(false);
  });

  it('extracts tblGrid column widths even when cells omit tcW', () => {
    const session = fromDocXml(
      '<w:tbl>' +
        '<w:tblGrid><w:gridCol w:w="3600"/><w:gridCol w:w="2400"/><w:gridCol w:w="3000"/></w:tblGrid>' +
        '<w:tr><w:tc><w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>B</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>C</w:t></w:r></w:p></w:tc></w:tr>' +
        '</w:tbl>' +
        '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>',
    );
    const tbl = session.getDocument().blocks[0] as TableBlock;
    expect(tbl.colWidthsPt).toEqual([180, 120, 150]);
  });
});

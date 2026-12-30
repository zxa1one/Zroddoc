import { describe, expect, it } from 'vitest';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import {
  createBlankDocx,
  IntactDocxSession,
  type ParagraphBlock,
  type TableBlock,
} from '../src/index.js';

function buildCustomDocx(
  body: string,
  options: {
    stylesExtra?: string;
    extraParts?: Record<string, string>;
    extraRels?: string;
  } = {},
) {
  const entries = unzipSync(createBlankDocx());
  const docXml = strFromU8(entries['word/document.xml']).replace(
    /<w:body>[\s\S]*?<\/w:body>/,
    () => `<w:body>${body}</w:body>`,
  );
  entries['word/document.xml'] = strToU8(docXml);

  if (options.stylesExtra) {
    const stylesXml = strFromU8(entries['word/styles.xml']).replace(
      /<\/w:styles>/,
      () => `${options.stylesExtra}</w:styles>`,
    );
    entries['word/styles.xml'] = strToU8(stylesXml);
  }
  if (options.extraRels) {
    const relsXml = strFromU8(entries['word/_rels/document.xml.rels']).replace(
      /<\/Relationships>/,
      () => `${options.extraRels}</Relationships>`,
    );
    entries['word/_rels/document.xml.rels'] = strToU8(relsXml);
  }
  if (options.extraParts) {
    for (const [partPath, xml] of Object.entries(options.extraParts)) {
      entries[partPath] = strToU8(xml);
    }
  }
  return IntactDocxSession.fromBuffer(zipSync(entries));
}

describe('Microsoft Word OOXML fidelity (pPr/rPr, table styles, borders, headers)', () => {
  it('does not inherit <w:pPr><w:rPr> underline/bold onto existing <w:r> runs', () => {
    const session = buildCustomDocx(
      `<w:p>
        <w:pPr><w:rPr><w:sz w:val="36"/><w:u w:val="single"/><w:b/></w:rPr></w:pPr>
        <w:r><w:rPr><w:sz w:val="36"/></w:rPr><w:t>学院：</w:t></w:r>
      </w:p>
      <w:p>
        <w:pPr><w:rPr><w:sz w:val="36"/><w:u w:val="single"/></w:rPr></w:pPr>
      </w:p>
      <w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>`,
    );

    const [pWithRun, pEmpty] = session.getDocument().blocks as ParagraphBlock[];
    // Existing run must NOT inherit underline or bold from <w:pPr><w:rPr>
    const seg = pWithRun.segments[0];
    expect(seg.kind).toBe('text');
    if (seg.kind === 'text') {
      expect(seg.format.underline).toBeUndefined();
      expect(seg.format.bold).toBeUndefined();
      expect(seg.format.fontSizePt).toBe(18);
    }
    // Empty paragraph keeps <w:pPr><w:rPr> in defaultFormat so UI shows U active
    expect(pEmpty.defaultFormat.underline).toBe(true);
    expect(pEmpty.defaultFormat.fontSizePt).toBe(18);
  });

  it('clears underline on both runs and <w:pPr><w:rPr>, and supports formatting empty paragraphs', () => {
    const session = buildCustomDocx(
      `<w:p>
        <w:pPr><w:rPr><w:sz w:val="36"/><w:u w:val="single"/></w:rPr></w:pPr>
        <w:r><w:rPr><w:sz w:val="36"/><w:u w:val="single"/></w:rPr><w:t>测试名</w:t></w:r>
      </w:p>
      <w:p>
        <w:pPr><w:rPr><w:sz w:val="36"/><w:u w:val="single"/></w:rPr></w:pPr>
      </w:p>
      <w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>`,
    );

    // 1. Toggle underline OFF on full-paragraph selection -> clears both run AND pPr/rPr
    const res1 = session.applyEdit({
      type: 'formatParagraph',
      targetId: 'body:p:0',
      format: { underline: false },
      range: { start: 0, end: 3 },
    });
    expect(res1.changed).toBe(true);
    const p0 = session.getDocument().blocks[0] as ParagraphBlock;
    expect(p0.defaultFormat.underline).toBe(false);
    expect(p0.segments[0].kind === 'text' && p0.segments[0].format.underline).toBe(false);

    // 2. Toggle underline OFF on an empty paragraph BEFORE typing -> newly typed text has no underline
    const res2 = session.applyEdit({
      type: 'formatParagraph',
      targetId: 'body:p:1',
      format: { underline: false },
    });
    expect(res2.changed).toBe(true);
    const p1BeforeType = session.getDocument().blocks[1] as ParagraphBlock;
    expect(p1BeforeType.defaultFormat.underline).toBe(false);

    session.applyEdit({
      type: 'editParagraphText',
      targetId: 'body:p:1',
      newText: '王教授',
    });
    const p1AfterType = session.getDocument().blocks[1] as ParagraphBlock;
    expect(p1AfterType.plainText).toBe('王教授');
    expect(p1AfterType.segments[0].kind === 'text' && p1AfterType.segments[0].format.underline).toBe(false);

    const { report } = session.exportAndVerify();
    expect(report.validZip).toBe(true);
    expect(report.untouchedSha256Verified).toBe(true);
  });

  it('inherits tblStyle Table Grid borders (color="auto" -> #000000), parses trHeight and tblPr/jc', () => {
    const tableGridStyle = `
      <w:style w:type="table" w:styleId="af0">
        <w:name w:val="Table Grid"/>
        <w:tblPr>
          <w:tblBorders>
            <w:top w:val="single" w:sz="4" w:space="0" w:color="auto"/>
            <w:left w:val="single" w:sz="4" w:space="0" w:color="auto"/>
            <w:bottom w:val="single" w:sz="4" w:space="0" w:color="auto"/>
            <w:right w:val="single" w:sz="4" w:space="0" w:color="auto"/>
            <w:insideH w:val="single" w:sz="4" w:space="0" w:color="auto"/>
            <w:insideV w:val="single" w:sz="4" w:space="0" w:color="auto"/>
          </w:tblBorders>
        </w:tblPr>
      </w:style>`;

    const session = buildCustomDocx(
      `<w:tbl>
        <w:tblPr>
          <w:tblStyle w:val="af0"/>
          <w:tblW w:w="0" w:type="auto"/>
          <w:jc w:val="center"/>
          <w:tblBorders>
            <w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>
            <w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>
            <w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>
            <w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>
          </w:tblBorders>
        </w:tblPr>
        <w:tblGrid><w:gridCol w:w="2040"/><w:gridCol w:w="5480"/></w:tblGrid>
        <w:tr>
          <w:trPr><w:trHeight w:val="1020"/></w:trPr>
          <w:tc>
            <w:tcPr><w:tcBorders><w:top w:val="nil"/><w:bottom w:val="nil"/></w:tcBorders><w:vAlign w:val="bottom"/></w:tcPr>
            <w:p><w:r><w:t>题目：</w:t></w:r></w:p>
          </w:tc>
          <w:tc>
            <w:tcPr><w:vAlign w:val="bottom"/></w:tcPr>
            <w:p><w:pPr><w:spacing w:line="460" w:lineRule="exact"/></w:pPr><w:r><w:rPr><w:spacing w:val="20"/></w:rPr><w:t>平衡小车</w:t></w:r></w:p>
          </w:tc>
        </w:tr>
      </w:tbl>
      <w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>`,
      { stylesExtra: tableGridStyle },
    );

    const tbl = session.getDocument().blocks[0] as TableBlock;
    expect(tbl.align).toBe('center');
    expect(tbl.borders?.top).toBe('none');
    expect(tbl.borders?.left).toBe('none');
    expect(tbl.borders?.right).toBe('none');
    expect(tbl.borders?.insideV).toBe('none');
    expect(tbl.borders?.bottom).toBe('1px solid #000000');
    expect(tbl.borders?.insideH).toBe('1px solid #000000');
    expect(tbl.rows[0].heightPt).toBe(51);
    expect(tbl.rows[0].cells[0].cellBorders?.bottom).toBe('none');

    const cellP = tbl.rows[0].cells[1].paragraphs[0];
    expect(cellP.lineHeightRule).toBe('exact');
    expect(cellP.lineHeightPt).toBe(23);
    expect(cellP.segments[0].kind === 'text' && cellP.segments[0].format.letterSpacingPt).toBe(1);
  });

  it('parses paragraph borders (<w:pBdr>) and maps per-section header/footer references', () => {
    const emptyHeader = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
      <w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p/></w:hdr>`;
    const chapterHeader = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
      <w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:p>
          <w:pPr><w:pBdr><w:bottom w:val="single" w:sz="6" w:space="3" w:color="000000"/></w:pBdr><w:jc w:val="center"/></w:pPr>
          <w:r><w:t>1 引言</w:t></w:r>
        </w:p>
      </w:hdr>`;

    const session = buildCustomDocx(
      `<w:p>
        <w:pPr>
          <w:sectPr>
            <w:headerReference w:type="default" r:id="rIdH1"/>
            <w:pgSz w:w="11906" w:h="16838"/>
          </w:sectPr>
        </w:pPr>
        <w:r><w:t>封面页</w:t></w:r>
      </w:p>
      <w:p><w:r><w:t>正文第一页</w:t></w:r></w:p>
      <w:sectPr>
        <w:headerReference w:type="default" r:id="rIdH2"/>
        <w:pgSz w:w="11906" w:h="16838"/>
      </w:sectPr>`,
      {
        extraRels:
          `<Relationship Id="rIdH1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>` +
          `<Relationship Id="rIdH2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header2.xml"/>`,
        extraParts: {
          'word/header1.xml': emptyHeader,
          'word/header2.xml': chapterHeader,
        },
      },
    );

    const doc = session.getDocument();
    expect(doc.sections).toHaveLength(2);
    expect(doc.sections[0].headerPartPath).toBe('word/header1.xml');
    expect(doc.sections[1].headerPartPath).toBe('word/header2.xml');
    // Only non-empty header2 is in doc.headers, so section 0 renders no header
    expect(doc.headers).toHaveLength(1);
    expect(doc.headers[0].partPath).toBe('word/header2.xml');
    expect(doc.headers[0].paragraphs[0].borders?.bottom).toBe('1px solid #000000');
  });
});

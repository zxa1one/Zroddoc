import { describe, expect, it } from 'vitest';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { createSampleDocx, IntactDocxSession, type ParagraphBlock } from '../src/index.js';

function getDocXml(session: IntactDocxSession): string {
  const { bytes } = session.exportAndVerify();
  return strFromU8(unzipSync(bytes)['word/document.xml']);
}

describe('surgical page setup and right-indent patching', () => {
  it('rotates portrait A4 to landscape and back while preserving headers, footers, and docGrid', () => {
    const entries = unzipSync(createSampleDocx());
    const withExtraSect = strFromU8(entries['word/document.xml']).replace(
      '</w:sectPr>',
      '<w:cols w:space="425"/><w:docGrid w:type="lines" w:linePitch="312"/></w:sectPr>',
    );
    entries['word/document.xml'] = strToU8(withExtraSect);
    const session = IntactDocxSession.fromBuffer(zipSync(entries));

    const res1 = session.applyEdit({
      type: 'updatePageSetup',
      pageSetup: { orientation: 'landscape' },
    });
    expect(res1.changed).toBe(true);
    expect(session.getDocument().pageSetup.orientation).toBe('landscape');
    expect(session.getDocument().pageSetup.widthPt).toBeCloseTo(841.9, 1);
    expect(session.getDocument().pageSetup.heightPt).toBeCloseTo(595.3, 1);

    const xmlLand = getDocXml(session);
    expect(xmlLand).toContain('w:orient="landscape"');
    expect(xmlLand).toContain('<w:headerReference w:type="default" r:id="rId3"/>');
    expect(xmlLand).toContain('<w:footerReference w:type="default" r:id="rId4"/>');
    expect(xmlLand).toContain('<w:cols w:space="425"/>');
    expect(xmlLand).toContain('<w:docGrid w:type="lines" w:linePitch="312"/>');

    // Undo restores portrait cleanly
    expect(session.undo()).toBe(true);
    expect(session.getDocument().pageSetup.orientation).toBe('portrait');
    expect(getDocXml(session)).not.toContain('w:orient="landscape"');
  });

  it('updates margins surgically while preserving untouched header/footer/gutter attributes', () => {
    const entries = unzipSync(createSampleDocx());
    const withFullPgMar = strFromU8(entries['word/document.xml']).replace(
      /<w:pgMar[^>]*\/>/,
      '<w:pgMar w:top="1440" w:right="1800" w:bottom="1440" w:left="1800" w:header="851" w:footer="992" w:gutter="283"/>',
    );
    entries['word/document.xml'] = strToU8(withFullPgMar);
    const session = IntactDocxSession.fromBuffer(zipSync(entries));

    const res = session.applyEdit({
      type: 'updatePageSetup',
      pageSetup: { marginLeftPt: 56.7, marginRightPt: 56.7 },
    });
    expect(res.changed).toBe(true);
    const { pageSetup } = session.getDocument();
    expect(pageSetup.marginLeftPt).toBeCloseTo(56.7, 1);
    expect(pageSetup.marginRightPt).toBeCloseTo(56.7, 1);
    expect(pageSetup.marginTopPt).toBe(72);
    expect(pageSetup.marginBottomPt).toBe(72);

    const { bytes, report } = session.exportAndVerify();
    expect(report.validZip).toBe(true);
    expect(report.untouchedSha256Verified).toBe(true);
    const xml = strFromU8(unzipSync(bytes)['word/document.xml']);
    expect(xml).toContain('w:header="851"');
    expect(xml).toContain('w:footer="992"');
    expect(xml).toContain('w:gutter="283"');
  });

  it('inserts pgSz and pgMar in valid OOXML order when sectPr lacks them and clamps extreme margins on small paper', () => {
    const entries = unzipSync(createSampleDocx());
    const minimalSect = strFromU8(entries['word/document.xml']).replace(
      /<w:sectPr>[\s\S]*?<\/w:sectPr>/,
      '<w:sectPr><w:headerReference w:type="default" r:id="rId3"/><w:docGrid w:linePitch="312"/></w:sectPr>',
    );
    entries['word/document.xml'] = strToU8(minimalSect);
    const session = IntactDocxSession.fromBuffer(zipSync(entries));

    session.applyEdit({
      type: 'updatePageSetup',
      pageSetup: { widthPt: 419.5, heightPt: 595.3, marginLeftPt: 220, marginRightPt: 220 },
    });
    const xml = getDocXml(session);
    const hdrIdx = xml.indexOf('<w:headerReference');
    const szIdx = xml.indexOf('<w:pgSz');
    const marIdx = xml.indexOf('<w:pgMar');
    const gridIdx = xml.indexOf('<w:docGrid');
    expect(hdrIdx).toBeLessThan(szIdx);
    expect(szIdx).toBeLessThan(marIdx);
    expect(marIdx).toBeLessThan(gridIdx);

    // Margins clamped so printable body width remains >= 72pt
    const ps = session.getDocument().pageSetup;
    expect(ps.widthPt - ps.marginLeftPt - ps.marginRightPt).toBeGreaterThanOrEqual(71.5);
  });

  it('patches paragraph right indent cleanly alongside first-line and left indents', () => {
    const session = IntactDocxSession.fromBuffer(createSampleDocx());
    const res = session.applyEdit({
      type: 'formatParagraphLayout',
      targetId: 'body:p:1',
      layout: { indentLeftPt: 28.3, indentFirstLinePt: 24, indentRightPt: 36 },
    });
    expect(res.changed).toBe(true);
    const p1 = session.getDocument().blocks[1] as ParagraphBlock;
    expect(p1.indentLeftPt).toBeCloseTo(28.3, 1);
    expect(p1.indentFirstLinePt).toBeCloseTo(24, 1);
    expect(p1.indentRightPt).toBeCloseTo(36, 1);

    // An explicit zero overrides any nonzero inherited right indent.
    session.applyEdit({
      type: 'formatParagraphLayout',
      targetId: 'body:p:1',
      layout: { indentRightPt: 0 },
    });
    const p1Cleared = session.getDocument().blocks[1] as ParagraphBlock;
    expect(p1Cleared.indentRightPt).toBe(0);
    expect(getDocXml(session)).toContain('w:right="0"');
    expect(p1Cleared.indentLeftPt).toBeCloseTo(28.3, 1);
  });
});

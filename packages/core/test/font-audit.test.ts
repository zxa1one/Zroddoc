import { expect, it } from 'vitest';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { createBlankDocx, IntactDocxSession } from '../src/index.js';

function fromRuns(runs: string, styles = '') {
  const files = unzipSync(createBlankDocx());
  const edit = (key: string, from: string, to: string) => {
    files[key] = strToU8(strFromU8(files[key]).replace(from, to));
  };
  edit('word/document.xml', '<w:r><w:t></w:t></w:r>', runs);
  edit('word/styles.xml', '<w:name w:val="Normal"/>', '<w:name w:val="Normal"/>' + styles);
  return IntactDocxSession.fromBuffer(zipSync(files), { installedFonts: ['Times New Roman'] });
}

it('does not audit a font catalog, empty paragraphs, whitespace or deleted runs as content', () => {
  const blank = IntactDocxSession.fromBuffer(createBlankDocx(), { installedFonts: [] });
  expect(blank.getDocument().compatibility.fonts).toEqual([]);
  const removed = fromRuns('<w:r><w:t>   </w:t></w:r><w:del><w:r><w:delText>删除</w:delText></w:r></w:del>');
  expect(removed.getDocument().compatibility.fonts).toEqual([]);
});

it('counts only the script slots in use, including the default paragraph style', () => {
  const font = '<w:rPr><w:rFonts w:ascii="Calibri" w:eastAsia="黑体"/></w:rPr>';
  const audit = (s: string) => fromRuns('<w:r><w:t>' + s + '</w:t></w:r>', font).getDocument().compatibility;
  expect(audit('中文，。')).toMatchObject({ missingWindowsFonts: ['黑体'] });
  expect(audit('abc')).toMatchObject({ missingWindowsFonts: ['Calibri'] });
  expect(audit('中文 ABC').missingWindowsFonts.sort()).toEqual(['Calibri', '黑体']);
});

it('refreshes aliases without rewriting original fonts, dirty state, or undo history', () => {
  const session = fromRuns('<w:r><w:t>文</w:t></w:r><w:r><w:rPr><w:rFonts w:eastAsia="SimSun"/></w:rPr><w:t>字</w:t></w:r>');
  expect(session.getDocument().compatibility.missingWindowsFonts).toEqual(['宋体']);
  const before = unzipSync(session.exportAndVerify().bytes);
  session.setInstalledFonts(['SimSun']);
  expect(session.getDocument().compatibility.fonts).toMatchObject([{ name: '宋体', installedOnSystem: true }]);
  expect(session.isDirty()).toBe(false);
  session.applyEdit({ type: 'editParagraphText', targetId: 'body:p:0', newText: '文字更新' });
  session.setInstalledFonts(['思源宋体']);
  expect(session.getDocument().compatibility.missingWindowsFonts).toHaveLength(1);
  expect(session.isDirty()).toBe(true);
  expect(session.canUndo()).toBe(true);
  const { bytes } = session.exportAndVerify();
  const after = unzipSync(bytes);
  for (const key of ['word/styles.xml', 'word/fontTable.xml']) expect(after[key]).toEqual(before[key]);
  expect(strFromU8(after['word/document.xml'])).not.toContain('思源宋体');
  const reopened = IntactDocxSession.fromBuffer(bytes, { installedFonts: ['SimSun'] });
  expect(reopened.getDocument().compatibility.missingWindowsFonts).toEqual([]);
  session.undo();
  expect(session.isDirty()).toBe(false);
});

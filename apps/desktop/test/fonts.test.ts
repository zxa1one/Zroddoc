import { expect, it } from 'vitest';
import { fontAliases, bundledPreview } from '../fonts.js';
import { buildFontStack } from '../src/components/richText.js';
import { openInFontBook } from '../electron/fontManager.js';

it('places each source font ahead of its substitute, with Latin before East Asian fonts', () => {
  const stack = buildFontStack({ fontFamily: 'Calibri', eastAsiaFont: '宋体' });
  expect(stack).toContain('"Calibri", "Zroddoc Carlito", "宋体", "SimSun", "Zroddoc Source Han Serif"');
  for (const name of ['微软雅黑', 'Microsoft YaHei', '黑体', 'SimHei']) {
    expect(bundledPreview(name)).toBe('思源黑体');
    expect(buildFontStack({ eastAsiaFont: name })).toContain('Zroddoc Source Han Sans');
  }
  expect(fontAliases('simSUN')).toContain('宋体');
  expect(fontAliases('思源宋体')).not.toContain('宋体');
  expect(fontAliases('Carlito')).not.toContain('Calibri');
});

it('rejects non-font files, relative paths and options before opening Font Book', async () => {
  for (const files of [[], ['/tmp/x.ttf', '/tmp/x.app'], ['--help.ttf'], ['bad.otf']]) {
    await expect(openInFontBook(files)).rejects.toThrow('字体文件');
  }
});

import { describe, expect, it } from 'vitest';
import { resolveCustomSaveTarget } from '../electron/saveTarget.js';

describe('custom save path and filename resolution', () => {
  it('expands home tilde, trims whitespace, and preserves .docx / .docm extension without double suffix', () => {
    const res1 = resolveCustomSaveTarget('~/Desktop/汇报', ' 2026年终总结 ', 'docx', '/Users/alice');
    expect(res1).toEqual({
      dirPath: '/Users/alice/Desktop/汇报',
      fileName: '2026年终总结.docx',
      fullPath: '/Users/alice/Desktop/汇报/2026年终总结.docx',
    });

    const res2 = resolveCustomSaveTarget('/tmp/out/', '报告.docx.docx', 'docx', '/Users/alice');
    expect(res2.fileName).toBe('报告.docx');
    expect(res2.fullPath).toBe('/tmp/out/报告.docx');

    // Macro-enabled .docm document keeps .docm even if user types .docx
    const res3 = resolveCustomSaveTarget('/tmp/out', '财务宏表.docx', 'docm', '/Users/alice');
    expect(res3.fileName).toBe('财务宏表.docm');
    expect(res3.fullPath).toBe('/tmp/out/财务宏表.docm');
  });

  it('rejects empty directory, empty filename, or path traversal / illegal characters', () => {
    expect(() => resolveCustomSaveTarget('   ', '文档', 'docx', '/Users/alice')).toThrow(/保存路径/);
    expect(() => resolveCustomSaveTarget('/tmp', '   ', 'docx', '/Users/alice')).toThrow(/文件名/);
    expect(() => resolveCustomSaveTarget('/tmp', '.docx', 'docx', '/Users/alice')).toThrow(/有效的文件名/);
    expect(() => resolveCustomSaveTarget('/tmp', '../evil', 'docx', '/Users/alice')).toThrow(/非法字符/);
    expect(() => resolveCustomSaveTarget('/tmp', 'a/b', 'docx', '/Users/alice')).toThrow(/非法字符/);
    expect(() => resolveCustomSaveTarget('/tmp', 'a:b', 'docx', '/Users/alice')).toThrow(/非法字符/);
  });
});

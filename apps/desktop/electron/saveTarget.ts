import path from 'path';

export interface ResolvedSaveTarget {
  dirPath: string;
  fileName: string;
  fullPath: string;
}

/**
 * Resolves a user-entered save directory and file name into a safe, normalized
 * absolute path preserving the document's true extension (.docx or .docm).
 */
export function resolveCustomSaveTarget(
  dirInput: string,
  baseNameInput: string,
  extension: 'docx' | 'docm',
  homeDir: string,
): ResolvedSaveTarget {
  const rawDir = dirInput.trim();
  if (!rawDir) {
    throw new Error('请选择或输入保存路径');
  }
  const expandedDir =
    rawDir === '~'
      ? homeDir
      : rawDir.startsWith('~/')
        ? path.join(homeDir, rawDir.slice(2))
        : rawDir;
  const dirPath = path.resolve(expandedDir);

  const rawName = baseNameInput.trim();
  if (!rawName) {
    throw new Error('请输入文件名');
  }
  if (/[\\/\0:]/.test(rawName) || rawName === '.' || rawName === '..') {
    throw new Error('文件名不能包含 / \\ : 等路径或非法字符');
  }

  const stripped = rawName.replace(/(?:\.doc[xm])+$/i, '').trim();
  if (!stripped || stripped === '.' || stripped === '..') {
    throw new Error('请输入有效的文件名');
  }

  const fileName = `${stripped}.${extension}`;
  return {
    dirPath,
    fileName,
    fullPath: path.join(dirPath, fileName),
  };
}

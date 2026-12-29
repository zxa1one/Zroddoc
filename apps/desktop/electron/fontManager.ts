import { execFile } from 'node:child_process';
import { promisify } from 'node:util';
import { fontAliases } from '../fonts.js';

const run = promisify(execFile);

// Read active family names from AppKit, including fonts outside ~/Library/Fonts.
// This static script never receives document content or user paths.
const fontQuery = `ObjC.import("AppKit");
JSON.stringify(ObjC.deepUnwrap($.NSFontManager.sharedFontManager.availableFontFamilies))`;

export async function listMacFonts(): Promise<string[]> {
  const { stdout } = await run('/usr/bin/osascript', ['-l', 'JavaScript', '-e', fontQuery], { timeout: 5000 });
  const families: string[] = JSON.parse(stdout);
  if (!Array.isArray(families) || !families.length) throw new Error('无法读取系统字体');
  return [...new Set(families.flatMap(fontAliases))].sort((a, b) => a.localeCompare(b));
}

export async function openInFontBook(files: string[]): Promise<void> {
  if (!files.length || files.some(file => !/\.(ttf|ttc|otf|otc)$/i.test(file) || !file.startsWith('/'))) {
    throw new Error('请选择 TTF、TTC、OTF 或 OTC 字体文件');
  }
  // Font Book validates the selected files and handles duplicates and installation.
  await run('/usr/bin/open', ['-b', 'com.apple.FontBook', ...files]);
}

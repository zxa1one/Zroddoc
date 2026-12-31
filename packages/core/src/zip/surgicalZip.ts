import { strFromU8, unzipSync, zipSync, type Zippable } from 'fflate';
import { sha256Hex } from '../utils/sha256.js';

const textDecoder = new TextDecoder('utf-8', { fatal: true });
const textEncoder = new TextEncoder();

// fflate invokes this only for names without the UTF-8 flag. Chinese ZIP
// writers may use UTF-8 without a flag, or the legacy GBK code page.
function decodeFilename(bytes: Uint8Array) {
  try { return textDecoder.decode(bytes); } catch {
    try { return new TextDecoder('gb18030', { fatal: true }).decode(bytes); }
    catch { return strFromU8(bytes, true); }
  }
}

function xmlEncoding(bytes?: Uint8Array) {
  if (!bytes) return 'utf-8';
  if ((bytes[0] === 0xff && bytes[1] === 0xfe) || (bytes[0] === 60 && bytes[1] === 0)) return 'utf-16le';
  if ((bytes[0] === 0xfe && bytes[1] === 0xff) || (bytes[0] === 0 && bytes[1] === 60)) return 'utf-16be';
  return 'utf-8';
}

/** Retain the source byte order, declaration and BOM on edited parts. */
export function encodeXmlPart(text: string, original?: Uint8Array): Uint8Array {
  const encoding = xmlEncoding(original);
  if (encoding === 'utf-8') {
    const bom = original?.[0] === 0xef && original[1] === 0xbb && original[2] === 0xbf;
    return textEncoder.encode(bom ? '\uFEFF' + text : text);
  }
  const bom = original?.[0] === 0xff || original?.[0] === 0xfe;
  const result = new Uint8Array((text.length + Number(bom)) * 2);
  const view = new DataView(result.buffer);
  const le = encoding === 'utf-16le';
  if (bom) view.setUint16(0, 0xfeff, le);
  for (let i = 0; i < text.length; i++) view.setUint16((i + Number(bom)) * 2, text.charCodeAt(i), le);
  return result;
}

export interface SurgicalZipArchive {
  entries: Map<string, Uint8Array>;
  originalOrder: string[];
  originalHashes: Map<string, string>;
  originalByteLength: number;
}

export function openSurgicalZip(bytes: Uint8Array): SurgicalZipArchive {
  const names = new Set<string>();
  const raw = unzipSync(bytes, {
    filenameDecoder: decodeFilename,
    filter: ({ name }) => {
      if (names.has(name)) throw new Error('文档含有重复的部件路径，无法安全保存 ' + name);
      names.add(name);
      return true;
    },
  });
  const entries = new Map<string, Uint8Array>();
  const originalHashes = new Map<string, string>();
  const originalOrder: string[] = [];

  for (const [path, data] of Object.entries(raw)) {
    const copy = new Uint8Array(data);
    entries.set(path, copy);
    originalOrder.push(path);
    originalHashes.set(path, sha256Hex(copy));
  }

  return {
    entries,
    originalOrder,
    originalHashes,
    originalByteLength: bytes.byteLength,
  };
}

export function readZipText(archive: SurgicalZipArchive, path: string): string | null {
  const buf = archive.entries.get(path);
  if (!buf) return null;
  const encoding = xmlEncoding(buf);
  return (encoding === 'utf-8' ? textDecoder : new TextDecoder(encoding, { fatal: true })).decode(buf);
}

/**
 * Re-packs the archive preserving the exact uncompressed bytes of every
 * untouched entry and writing only the explicitly overridden XML entries
 * and any newly added binary assets (e.g. inserted images).
 */
export function writeSurgicalZip(
  archive: SurgicalZipArchive,
  modifiedTextEntries: Map<string, string>,
  addedBinaryEntries?: Map<string, Uint8Array>,
): Uint8Array {
  const payload: Zippable = Object.create(null);
  const paths = new Set([...archive.originalOrder, ...modifiedTextEntries.keys(), ...(addedBinaryEntries?.keys() ?? [])]);
  for (const path of paths) {
    const xml = modifiedTextEntries.get(path);
    const original = archive.entries.get(path);
    const data = xml !== undefined ? encodeXmlPart(xml, original) : addedBinaryEntries?.get(path) ?? original!;
    const store = data.length === 0 || /\.(png|jpe?g|gif|webp|mp4|zip|emf|wmf|bin)$/i.test(path);
    payload[path] = [data, { level: store ? 0 : 6 }];
  }

  return zipSync(payload);
}

export function bytesToBase64(bytes: Uint8Array): string {
  if (typeof Buffer !== 'undefined') {
    return Buffer.from(bytes).toString('base64');
  }
  let binary = '';
  const chunkSize = 0x8000;
  for (let i = 0; i < bytes.length; i += chunkSize) {
    binary += String.fromCharCode(...bytes.subarray(i, i + chunkSize));
  }
  return btoa(binary);
}

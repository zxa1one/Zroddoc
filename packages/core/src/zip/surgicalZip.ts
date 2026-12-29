import { unzipSync, zipSync, type Zippable } from 'fflate';
import { sha256Hex } from '../utils/sha256.js';

const textDecoder = new TextDecoder('utf-8');
const textEncoder = new TextEncoder();

export interface SurgicalZipArchive {
  entries: Map<string, Uint8Array>;
  originalOrder: string[];
  originalHashes: Map<string, string>;
  originalByteLength: number;
}

export function openSurgicalZip(bytes: Uint8Array): SurgicalZipArchive {
  const raw = unzipSync(bytes);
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
  // Strip UTF-8 BOM only if present when decoding, preserving cleanly
  const text = textDecoder.decode(buf);
  return text.startsWith('\uFEFF') ? text.slice(1) : text;
}

export function encodeUtf8(text: string): Uint8Array {
  return textEncoder.encode(text);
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
  const payload: Zippable = {};

  for (const path of archive.originalOrder) {
    if (modifiedTextEntries.has(path)) {
      payload[path] = [encodeUtf8(modifiedTextEntries.get(path)!), { level: 6 }];
    } else if (addedBinaryEntries?.has(path)) {
      const bin = addedBinaryEntries.get(path)!;
      const isAlreadyCompressed = /\.(png|jpe?g|gif|webp|mp4|zip|emf|wmf|bin)$/i.test(path);
      payload[path] = [bin, { level: isAlreadyCompressed ? 0 : 6 }];
    } else {
      const raw = archive.entries.get(path)!;
      const isAlreadyCompressed = /\.(png|jpe?g|gif|webp|mp4|zip|emf|wmf|bin)$/i.test(path);
      payload[path] = [raw, { level: isAlreadyCompressed ? 0 : 6 }];
    }
  }

  for (const [path, xml] of modifiedTextEntries.entries()) {
    if (!archive.entries.has(path)) {
      payload[path] = [encodeUtf8(xml), { level: 6 }];
    }
  }

  if (addedBinaryEntries) {
    for (const [path, bin] of addedBinaryEntries.entries()) {
      if (!archive.entries.has(path)) {
        const isAlreadyCompressed = /\.(png|jpe?g|gif|webp|mp4|zip|emf|wmf|bin)$/i.test(path);
        payload[path] = [bin, { level: isAlreadyCompressed ? 0 : 6 }];
      }
    }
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

import { EventEmitter } from 'node:events';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { afterEach, expect, it, vi } from 'vitest';
import { createSampleDocx, IntactDocxSession } from '@intact-office/core';
import type { WorkspaceStatePayload } from '../electron/main.js';

// Exercise the desktop lifecycle and filesystem without opening native windows in CI.
const root = fs.mkdtempSync(path.join(os.tmpdir(), 'intact-workspace-'));
const directory = path.join(root, 'recovery');
const legacy = path.join(directory, 'tab-1.docx');
const damaged = path.join(directory, 'tab-2.docx');
const saved = path.join(root, 'saved.docx');
const contents = Object.assign(new EventEmitter(), { send: vi.fn() });
const handlers = new Map<string, (...args: unknown[]) => unknown>();
let recover: () => void;
const showMessageBox = vi.fn();
const showSaveDialog = vi.fn();

afterEach(() => {
  vi.restoreAllMocks();
  vi.doUnmock('electron');
  fs.rmSync(root, { recursive: true, force: true });
});

it('skips damaged files, reoffers deferred copies and keeps them until Save As succeeds', async () => {
  fs.mkdirSync(directory);
  fs.writeFileSync(legacy, createSampleDocx());
  fs.writeFileSync(damaged, 'invalid');
  fs.utimesSync(legacy, new Date(0), new Date(0));
  vi.spyOn(console, 'error').mockImplementation(() => {});
  showMessageBox.mockResolvedValueOnce({ response: 0 }) // Try damaged file first.
    .mockResolvedValueOnce({ response: 0 }) // Continue after warning.
    .mockResolvedValueOnce({ response: 1 }) // Defer valid file.
    .mockResolvedValueOnce({ response: 1 }) // Skip damaged file on second pass.
    .mockResolvedValueOnce({ response: 0 }); // Restore valid file.
  vi.doMock('electron', () => ({
    app: { on: vi.fn(), getPath: () => root, whenReady: async () => {}, requestSingleInstanceLock: () => true },
    BrowserWindow: class extends EventEmitter {
      webContents = contents;
      isDestroyed() { return false; }
      loadURL() {}
      loadFile() {}
    },
    ipcMain: { on: vi.fn(), handle: (key: string, fn: () => unknown) => handlers.set(key, fn) },
    dialog: { showMessageBox, showSaveDialog },
    Menu: {
      setApplicationMenu: vi.fn(),
      buildFromTemplate(menu: Electron.MenuItemConstructorOptions[]) {
        const files = menu.find(m => m.label === '文件')!.submenu as Electron.MenuItemConstructorOptions[];
        recover = files.find(m => m.label?.startsWith('恢复未保存'))!.click as () => void;
      },
    },
  }));
  await import('../electron/main.js');
  const workspace = () => handlers.get('doc:get-workspace')!() as WorkspaceStatePayload;
  contents.emit('did-finish-load');
  await vi.waitFor(() => expect(showMessageBox).toHaveBeenCalledTimes(3));
  expect(showMessageBox.mock.calls[1][1].type).toBe('warning');
  expect(workspace().tabs).toEqual([]);
  expect(fs.existsSync(legacy)).toBe(true);
  recover();
  await vi.waitFor(() => expect(workspace().activeSession).toMatchObject({
    filePath: null, isDirty: true, document: { fileName: 'tab-1（已恢复）.docx' },
  }));
  const save = handlers.get('doc:save')!;
  showSaveDialog.mockResolvedValueOnce({ canceled: true })
    .mockResolvedValueOnce({ filePath: path.join(root, 'missing', 'saved.docx') })
    .mockResolvedValueOnce({ filePath: saved });
  await expect(save()).resolves.toBeNull();
  await expect(save()).rejects.toThrow();
  expect(fs.existsSync(legacy)).toBe(true);
  expect(workspace().activeSession?.isDirty).toBe(true);
  await save();
  expect(workspace().activeSession).toMatchObject({ filePath: saved, isDirty: false });
  expect(IntactDocxSession.fromBuffer(fs.readFileSync(saved)).getDocument().blocks.length).toBeGreaterThan(0);
  expect(fs.existsSync(legacy)).toBe(false);
  expect(fs.readFileSync(damaged, 'utf8')).toBe('invalid');
});

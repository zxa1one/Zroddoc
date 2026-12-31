import { EventEmitter } from 'node:events';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { afterEach, beforeEach, expect, it, vi } from 'vitest';
import { createSampleDocx, IntactDocxSession } from '@intact-office/core';
import type { WorkspaceStatePayload } from '../electron/main.js';

// Exercise the desktop lifecycle and filesystem without opening native windows in CI.
let root: string;
let directory: string;
let saved: string;
const contents = Object.assign(new EventEmitter(), {
  send: vi.fn(), mainFrame: {}, paste: vi.fn(), selectAll: vi.fn(), undo: vi.fn(), redo: vi.fn(),
});
const quit = vi.fn();
const close = vi.fn();
const appEvents = new EventEmitter();
let createdWindows: Array<EventEmitter & { show: ReturnType<typeof vi.fn>; focus: ReturnType<typeof vi.fn> }> = [];
const handlers = new Map<string, (...args: unknown[]) => unknown>();
let recover: () => void;
const showMessageBox = vi.fn();
const showSaveDialog = vi.fn();

afterEach(() => {
  vi.useRealTimers();
  contents.removeAllListeners();
  appEvents.removeAllListeners();
  createdWindows = [];
  vi.restoreAllMocks();
  vi.doUnmock('electron');
  fs.rmSync(root, { recursive: true, force: true });
});

const invoke = (name: string, arg?: unknown) => handlers.get('doc:' + name)!({}, arg);
const workspace = () => handlers.get('doc:get-workspace')!() as WorkspaceStatePayload;

beforeEach(async () => {
  vi.resetModules();
  root = fs.mkdtempSync(path.join(os.tmpdir(), 'intact-workspace-'));
  directory = path.join(root, 'recovery');
  saved = path.join(root, 'saved.docx');
  showMessageBox.mockReset();
  showSaveDialog.mockReset();
  vi.clearAllMocks();
  appEvents.removeAllListeners();
  createdWindows = [];
  handlers.clear();
  vi.doMock('electron', () => ({
    app: {
      on: (evt: string, fn: (...args: unknown[]) => void) => appEvents.on(evt, fn),
      focus: vi.fn(),
      quit,
      getPath: () => root,
      whenReady: async () => {},
      requestSingleInstanceLock: () => true,
    },
    BrowserWindow: class extends EventEmitter {
      webContents = contents;
      close = close;
      show = vi.fn();
      focus = vi.fn();
      isMinimized() { return false; }
      restore() {}
      isDestroyed() { return false; }
      loadURL() {}
      loadFile() {}
      constructor() {
        super();
        createdWindows.push(this);
      }
    },
    ipcMain: { on: (key: string, fn: () => void) => handlers.set(key, fn), handle: (key: string, fn: () => unknown) => handlers.set(key, fn) },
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
});

it('skips damaged files, reoffers deferred copies and keeps them until Save As succeeds', async () => {
  const legacy = path.join(directory, 'tab-1.docx');
  const damaged = path.join(directory, 'tab-2.docx');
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

it('follows the latest successful save across undo, failed Save As, recovery and redo', async () => {
  vi.useFakeTimers();
  const edit = (newText: string) => invoke('apply-edit', {
    type: 'editParagraphText', targetId: 'body:p:1', newText,
  });
  fs.writeFileSync(saved, createSampleDocx());
  invoke('open-path', saved);
  edit('第一版');
  await invoke('save');
  const first = IntactDocxSession.fromBuffer(fs.readFileSync(saved)).getDocument();
  expect(workspace().activeSession).toMatchObject({ canUndo: true, isDirty: false, changes: [] });
  edit('第二版');
  await invoke('save');
  const second = fs.readFileSync(saved);
  invoke('undo');
  expect(workspace().activeSession).toMatchObject({
    isDirty: true, canUndo: true, canRedo: true, changes: [{ before: '第二版', after: '第一版' }],
  });
  vi.advanceTimersByTime(2000);
  const [snapshot] = fs.readdirSync(directory);
  const recovered = IntactDocxSession.fromBuffer(fs.readFileSync(path.join(directory, snapshot)));
  expect(recovered.getDocument().blocks[1]).toMatchObject({ plainText: '第一版' });
  expect(fs.readFileSync(saved)).toEqual(second);

  const copy = path.join(root, '副本.docx');
  showSaveDialog.mockResolvedValueOnce({ canceled: true })
    .mockResolvedValueOnce({ filePath: path.join(root, 'missing', 'failed.docx') })
    .mockResolvedValueOnce({ filePath: copy });
  await expect(invoke('save-as')).resolves.toBeNull();
  await expect(invoke('save-as')).rejects.toThrow();
  expect(workspace().activeSession).toMatchObject({ filePath: saved, isDirty: true, canRedo: true });
  expect(fs.readdirSync(directory)).toEqual([snapshot]);
  invoke('redo');
  expect(workspace().activeSession?.isDirty).toBe(false);
  expect(fs.readdirSync(directory)).toEqual([]);
  invoke('undo');
  await invoke('save-as');
  expect(workspace().activeSession).toMatchObject({
    filePath: copy, document: { fileName: '副本.docx' }, isDirty: false, canUndo: true, canRedo: true,
  });
  // Separate exports have different ZIP timestamps. Compare the reopened documents.
  expect(IntactDocxSession.fromBuffer(fs.readFileSync(copy)).getDocument()).toEqual(first);
  invoke('redo');
  expect(workspace().activeSession?.isDirty).toBe(true);
  invoke('reset-all');
  expect(workspace().activeSession?.document.blocks[1]).toMatchObject({ plainText: '第一版' });
  expect(workspace().activeSession?.isDirty).toBe(false);
  expect(fs.readFileSync(saved)).toEqual(second);
});

// Inert bytes exercise package preservation without running or distributing a macro.
function macroPackage(withProject = true) {
  const parts = unzipSync(createSampleDocx());
  const rels = 'word/_rels/document.xml.rels';
  let types = strFromU8(parts['[Content_Types].xml']).replace(
    'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml',
    'application/vnd.ms-word.document.macroEnabled.main+xml',
  );
  if (withProject) {
    types = types.replace('</Types>',
      '<Override PartName="/word/vbaProject.bin" ContentType="application/vnd.ms-office.vbaProject"/></Types>');
    parts[rels] = strToU8(strFromU8(parts[rels]).replace('</Relationships>',
      '<Relationship Id="rIdVba" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/></Relationships>'));
    parts['word/vbaProject.bin'] = new Uint8Array([0, 255, 66, 17, 23, 0, 12]);
  }
  parts['[Content_Types].xml'] = strToU8(types);
  return zipSync(parts);
}

it('keeps macro parts, relationships, content types and history through Save As and Save', async () => {
  const source = path.join(root, '预算.v2.DOCM');
  const original = macroPackage();
  fs.writeFileSync(source, original);
  invoke('open-path', source);
  invoke('apply-edit', { type: 'editParagraphText', targetId: 'body:p:1', newText: '更新预算' });
  const copy = path.join(root, '预算副本.docm');
  showSaveDialog.mockResolvedValueOnce({ filePath: copy + '.docx' });
  await invoke('save-as');
  expect(showSaveDialog.mock.calls[0][1]).toMatchObject({
    defaultPath: path.join(root, '预算.v2-已无损修改.docm'),
    filters: [{ extensions: ['docm'] }],
  });
  expect(workspace().activeSession).toMatchObject({
    filePath: copy, canUndo: true, isDirty: false, document: { fileName: '预算副本.docm' },
  });
  invoke('apply-edit', { type: 'editParagraphText', targetId: 'body:p:1', newText: '最终预算' });
  await invoke('save');
  expect(showSaveDialog).toHaveBeenCalledTimes(1);
  expect(fs.existsSync(copy + '.docx')).toBe(false);
  expect(fs.readFileSync(source)).toEqual(Buffer.from(original));
  const output = fs.readFileSync(copy);
  const reopened = IntactDocxSession.fromBuffer(output).getDocument();
  expect(reopened.blocks[1]).toMatchObject({ plainText: '最终预算' });
  expect(reopened.compatibility.hasMacros).toBe(true);
  const before = unzipSync(original);
  const after = unzipSync(output);
  expect(Object.keys(after).sort()).toEqual(Object.keys(before).sort());
  for (const name of Object.keys(before)) {
    if (name !== 'word/document.xml') expect(after[name]).toEqual(before[name]);
  }
});

it('recognizes mislabeled macro-enabled packages without VBA and protects existing corrected paths', async () => {
  vi.useFakeTimers();
  const original = macroPackage(false);
  fs.writeFileSync(saved, original);
  invoke('open-path', saved);
  expect(workspace().activeSession?.document.compatibility.hasMacros).toBe(false);
  invoke('apply-edit', { type: 'editParagraphText', targetId: 'body:p:1', newText: '待保存' });
  vi.advanceTimersByTime(2000);
  const [backup] = fs.readdirSync(directory);
  expect(backup).toMatch(/--saved\.docm$/);
  const existing = path.join(root, '文档.docm');
  fs.writeFileSync(existing, '请勿覆盖');
  showSaveDialog.mockResolvedValueOnce({ filePath: path.join(root, '文档.docx') })
    .mockResolvedValueOnce({ filePath: path.join(root, '新副本') });
  showMessageBox.mockResolvedValueOnce({ response: 0 });
  await expect(invoke('save')).resolves.toBeNull();
  expect(showMessageBox.mock.calls[0][1]).toMatchObject({ cancelId: 0, defaultId: 0 });
  expect(fs.readFileSync(existing, 'utf8')).toBe('请勿覆盖');
  expect(workspace().activeSession).toMatchObject({ isDirty: true, filePath: saved });
  expect(fs.readdirSync(directory)).toEqual([backup]);
  await invoke('save');
  expect(workspace().activeSession?.filePath).toBe(path.join(root, '新副本.docm'));
  expect(fs.readFileSync(saved)).toEqual(Buffer.from(original));
  expect(fs.readdirSync(directory)).toEqual([]);
});

it('offers .docm even for a legacy .docx recovery file and respects uppercase extensions', async () => {
  fs.mkdirSync(directory);
  const legacy = path.join(directory, 'tab-3.docx');
  fs.writeFileSync(legacy, macroPackage());
  showMessageBox.mockResolvedValueOnce({ response: 0 });
  contents.emit('did-finish-load');
  await vi.waitFor(() => expect(workspace().activeSession?.isDirty).toBe(true));
  const copy = path.join(root, '恢复.DOCM');
  showSaveDialog.mockResolvedValueOnce({ filePath: copy });
  await invoke('save');
  expect(showSaveDialog.mock.calls[0][1].defaultPath).toBe(path.join(root, 'tab-3（已恢复）.docm'));
  expect(workspace().activeSession?.filePath).toBe(copy);
  expect(fs.existsSync(legacy)).toBe(false);
  expect(unzipSync(fs.readFileSync(copy))['word/vbaProject.bin']).toBeDefined();
});

it('keeps ordinary documents in .docx when a conflicting extension is typed', async () => {
  fs.writeFileSync(saved, createSampleDocx());
  invoke('open-path', saved);
  showSaveDialog.mockResolvedValueOnce({ filePath: path.join(root, '普通.docm') });
  await invoke('save-as');
  expect(showSaveDialog.mock.calls[0][1]).toMatchObject({
    defaultPath: path.join(root, 'saved-已无损修改.docx'),
    filters: [{ extensions: ['docx'] }],
  });
  expect(workspace().activeSession?.filePath).toBe(path.join(root, '普通.docx'));
});

it('loads existing history newest first and promotes a reopened document without duplicating its tab', () => {
  const history = path.join(root, 'recent-files.json');
  fs.writeFileSync(history, 'broken');
  expect(invoke('get-recent')).toEqual([]);
  const other = path.join(root, '报告.docm');
  fs.writeFileSync(saved, createSampleDocx());
  fs.copyFileSync(saved, other);
  const item = (file: string, day: number) => ({
    path: file, name: 'old name', openedAt: new Date(2023, 0, day).toISOString(),
  });
  fs.writeFileSync(history, JSON.stringify([
    item(saved, 1), item(other, 2), item(other, 3), item(path.join(root, 'missing.docx'), 4),
    item(history, 5), null, { path: saved, openedAt: 'invalid' },
  ]));
  expect(invoke('get-recent')).toEqual([
    { ...item(other, 3), name: '报告.docm' }, { ...item(saved, 1), name: 'saved.docx' },
  ]);
  invoke('open-path', saved);
  fs.writeFileSync(history, JSON.stringify([item(other, 2), item(saved, 1)]));
  invoke('open-path', saved);
  expect(workspace().tabs).toHaveLength(1);
  expect(invoke('get-recent')).toMatchObject([{ path: saved }, { path: other }]);
  fs.unlinkSync(other);
  expect(invoke('get-recent')).toMatchObject([{ path: saved }]);
});

it('creates a truly blank document and only adds it to history after saving', async () => {
  invoke('new-blank');
  const blocks = workspace().activeSession!.document.blocks;
  expect(blocks).toMatchObject([{ plainText: '' }]);
  expect(invoke('get-recent')).toEqual([]);
  invoke('apply-edit', { type: 'editParagraphText', targetId: blocks[0].id, newText: '新文档' });
  showSaveDialog.mockResolvedValueOnce({ filePath: saved });
  await invoke('save');
  expect(invoke('get-recent')).toMatchObject([{ path: saved }]);
  const reopened = IntactDocxSession.fromBuffer(fs.readFileSync(saved));
  expect(reopened.getDocument().blocks).toMatchObject([{ plainText: '新文档' }]);
});

it('opens .docx from macOS open-file even when renderer is loading or all windows were closed', () => {
  fs.writeFileSync(saved, createSampleDocx());

  // 1. open-file arrives before React calls get-workspace (cold start race)
  const ev1 = { preventDefault: vi.fn() };
  appEvents.emit('open-file', ev1, saved);
  expect(ev1.preventDefault).toHaveBeenCalled();
  expect(workspace().activeSession?.filePath).toBe(saved);

  // 2. Window closed (windowless macOS dock state) -> open-file recreates window and opens file
  createdWindows.at(-1)!.emit('closed');
  expect(createdWindows).toHaveLength(1);
  const second = path.join(root, 'double-clicked.docx');
  fs.copyFileSync(saved, second);
  const ev2 = { preventDefault: vi.fn() };
  appEvents.emit('open-file', ev2, second);
  expect(createdWindows).toHaveLength(2);
  expect(workspace().activeSession?.filePath).toBe(second);

  // 3. Window open and renderer ready -> open-file pushes doc:external-opened immediately and focuses window
  const ev3 = { preventDefault: vi.fn() };
  appEvents.emit('open-file', ev3, saved);
  expect(contents.send).toHaveBeenCalledWith('doc:external-opened', expect.objectContaining({
    activeSession: expect.objectContaining({ filePath: saved }),
  }));
  expect(createdWindows.at(-1)!.show).toHaveBeenCalled();
});

it('scopes native editing to the main frame and known editing commands', () => {
  const event = { sender: contents, senderFrame: contents.mainFrame };
  const invokeNative = handlers.get('editor:native')!;
  for (const key of ['paste','selectAll','undo','redo'] as const) {
    invokeNative({ ...event, senderFrame: {} }, key);
    invokeNative({ ...event, sender: {} }, key);
    expect(contents[key]).not.toHaveBeenCalled();
    invokeNative(event, key);
    expect(contents[key]).toHaveBeenCalledOnce();
  }
  invokeNative(event, 'send');
  expect(contents.send).not.toHaveBeenCalled();
});

it('cancels quitting without losing the draft, then resumes only after discarding', async () => {
  fs.writeFileSync(saved, createSampleDocx());
  invoke('open-path', saved);
  handlers.get('doc:recovery-draft')!({sender:contents},workspace().activeTabId,
    {type:'editParagraphText', targetId:'body:p:1',newText:'unsaved'});
  const preventDefault = vi.fn();
  const attempt = () => createdWindows[0].emit('close', {preventDefault});
  showMessageBox.mockResolvedValueOnce({ response:0 }).mockResolvedValueOnce({ response:0 }).mockResolvedValueOnce({ response:1 });
  appEvents.emit('before-quit');
  attempt();
  await new Promise(resolve => setImmediate(resolve));
  expect(quit).not.toHaveBeenCalled();
  expect(showMessageBox.mock.calls[0][1].buttons[1]).toContain('退出');
  attempt();
  await new Promise(resolve => setImmediate(resolve));
  expect(showMessageBox.mock.calls[1][1].buttons[1]).toContain('关闭窗口');
  appEvents.emit('before-quit');
  attempt();
  await new Promise(resolve => setImmediate(resolve));
  expect(preventDefault).toHaveBeenCalledTimes(3);
  expect(close).not.toHaveBeenCalled();
  expect(quit).toHaveBeenCalledOnce();
});

it('clears pending drafts on reset and removes temp files after a failed rename', async () => {
  const { writeAtomic } = await import('../electron/recovery.js');
  fs.writeFileSync(saved, createSampleDocx());
  invoke('open-path', saved);
  const original = workspace().activeSession!.document.blocks[1];
  handlers.get('doc:recovery-draft')!({sender:contents},workspace().activeTabId,
    {type:'editParagraphText',targetId:'body:p:1',newText:'unsaved'});
  invoke('reset-all');
  invoke('undo');
  expect(workspace().activeSession?.document.blocks[1]).toEqual(original);
  expect(workspace().activeSession?.canRedo).toBe(false);
  const rename = vi.spyOn(fs,'renameSync').mockImplementationOnce(() => { throw new Error('rename failed'); });
  const before = fs.readFileSync(saved);
  expect(() => writeAtomic(saved,Buffer.from('test'))).toThrow('rename failed');
  expect(fs.readdirSync(root).filter(f => f.endsWith('.tmp'))).toEqual([]);
  expect(fs.readFileSync(saved)).toEqual(before);
  rename.mockRestore();
});

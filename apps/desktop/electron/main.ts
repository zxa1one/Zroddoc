import { app, BrowserWindow, dialog, ipcMain, Menu, nativeImage, shell } from 'electron';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { writeAtomic, listSnapshots, openSnapshot, TabRecovery, type ParagraphDraft, type Snapshot } from './recovery.js';
import { listMacFonts, openInFontBook } from './fontManager.js';
import { resolveCustomSaveTarget } from './saveTarget.js';
import {
  createBlankDocx,
  IntactDocxSession,
  type ChangeRecord,
  type DocxDocumentModel,
  type EditOperation,
  type SaveVerificationReport,
} from '@intact-office/core';

export interface SessionStatePayload {
  tabId: string;
  filePath: string | null;
  document: DocxDocumentModel;
  changes: ChangeRecord[];
  isDirty: boolean;
  canUndo: boolean;
  canRedo: boolean;
  lastSaveReport: SaveVerificationReport | null;
  lastSavedPath: string | null;
  hasOnlyOffice: boolean;
}

export interface TabSummary {
  tabId: string;
  fileName: string;
  filePath: string | null;
  isDirty: boolean;
}

export interface WorkspaceStatePayload {
  tabs: TabSummary[];
  activeTabId: string | null;
  activeSession: SessionStatePayload | null;
}

interface OpenTab {
  tabId: string;
  session: IntactDocxSession;
  recovery: TabRecovery;
  filePath: string | null;
  lastSaveReport: SaveVerificationReport | null;
  lastSavedPath: string | null;
}

interface RecentItem {
  path: string;
  name: string;
  openedAt: string;
}

let mainWindow: BrowserWindow | null = null;
let quitRequested = false;
app.on('before-quit', () => { quitRequested = true; });
let appReady = false;
let rendererReady = false;
const openTabs = new Map<string, OpenTab>();
const tabOrder: string[] = [];
let activeTabId: string | null = null;
let tabSeq = 1;
const pendingOpenPaths: string[] = [];
let recoveryDialogOpen = false;

function isSupportedDocPath(filePath: string): boolean {
  return /\.(docx|docm)$/i.test(filePath);
}

function focusMainWindow(): void {
  if (!mainWindow || mainWindow.isDestroyed()) return;
  if (typeof mainWindow.isMinimized === 'function' && mainWindow.isMinimized()) mainWindow.restore();
  mainWindow.show?.();
  mainWindow.focus?.();
  if (process.platform === 'darwin' && typeof app.focus === 'function') {
    app.focus({ steal: true });
  }
}

function flushPendingOpens(): WorkspaceStatePayload | null {
  if (!appReady || pendingOpenPaths.length === 0) return null;
  let lastWorkspace: WorkspaceStatePayload | null = null;
  while (pendingOpenPaths.length > 0) {
    const filePath = pendingOpenPaths.shift()!;
    if (!isSupportedDocPath(filePath) || !fs.existsSync(filePath)) continue;
    try {
      lastWorkspace = openDocxFromPath(filePath);
    } catch (err) {
      console.error('Failed to open external document:', filePath, err);
    }
  }
  if (lastWorkspace && mainWindow && !mainWindow.isDestroyed() && rendererReady) {
    mainWindow.webContents.send('doc:external-opened', lastWorkspace);
    focusMainWindow();
  }
  return lastWorkspace;
}

function queueExternalOpen(filePath: string): void {
  if (!filePath || !isSupportedDocPath(filePath)) return;
  const resolved = path.resolve(filePath);
  if (!pendingOpenPaths.includes(resolved)) {
    pendingOpenPaths.push(resolved);
  }
  if (!appReady) return;
  if (!mainWindow || mainWindow.isDestroyed()) {
    createWindow();
    return;
  }
  if (rendererReady) {
    flushPendingOpens();
  } else {
    focusMainWindow();
  }
}

function queueDocxArgs(argv: string[]): void {
  for (const arg of argv.slice(1)) {
    if (!arg || arg.startsWith('-')) continue;
    if (isSupportedDocPath(arg) && fs.existsSync(arg)) {
      queueExternalOpen(arg);
    }
  }
}

const hasOnlyOffice = fs.existsSync('/Applications/ONLYOFFICE.app');

let installedFonts: string[] | undefined;
let fontScan: Promise<string[]> | undefined;

async function refreshFonts(): Promise<boolean> {
  if (process.platform !== 'darwin') return false;
  fontScan ??= listMacFonts().finally(() => { fontScan = undefined; });
  const fonts = await fontScan;
  const previous = installedFonts;
  if (previous && previous.length === fonts.length && fonts.every((font, i) => previous[i] === font)) return false;
  installedFonts = fonts;
  for (const tab of openTabs.values()) tab.session.setInstalledFonts(fonts);
  return true;
}

function getRecoveryDir(): string {
  return path.join(app.getPath('userData'), 'recovery');
}

function newRecovery(session: IntactDocxSession, source?: Snapshot) {
  return new TabRecovery(getRecoveryDir(), session, (error) => {
    console.error('Recovery file operation failed', error);
    if (mainWindow) void dialog.showMessageBox(mainWindow, {
      type: 'warning',
      message: `「${session.getDocument().fileName}」的恢复副本更新失败`,
      detail: '请手动保存文档，并检查本机存储空间和文件权限。',
    });
  }, source);
}

async function offerRecovery(startup: boolean) {
  const win = mainWindow;
  if (!win || recoveryDialogOpen) return;
  recoveryDialogOpen = true;
  try {
    const active = new Set(Array.from(openTabs.values(), tab => tab.recovery.path));
    const pending = listSnapshots(getRecoveryDir()).filter(file => !active.has(file.path));
    if (!pending.length && !startup) {
      await dialog.showMessageBox(win, { message: '没有待恢复的文档' });
    }
    for (const snapshot of pending) {
      if (win.isDestroyed()) break;
      const time = snapshot.modified.toLocaleString('zh-CN', { hour12: false });
      const { response } = await dialog.showMessageBox(win, {
        type: 'question',
        message: `发现未保存的文档「${snapshot.name}」`,
        detail: `上次备份时间 ${time}。恢复后会打开独立副本，不会覆盖原文件。选择“稍后”可从“文件”菜单重新打开。`,
        buttons: ['恢复副本', '稍后', '移到废纸篓'],
        defaultId: 0,
        cancelId: 1,
      });
      if (win.isDestroyed()) break;
      if (response === 1) continue;
      try {
        if (response === 2) {
          await shell.trashItem(snapshot.path);
          continue;
        }
        const session = openSnapshot(snapshot, { installedFonts, author: os.userInfo().username });
        const workspace = addTab(session, null, snapshot);
        win.webContents.send('doc:external-opened', workspace);
      } catch (err) {
        console.error('Could not process recovery file', err);
        const answer = await dialog.showMessageBox(win, {
          type: 'warning',
          message: `无法处理「${snapshot.name}」的恢复副本`,
          detail: '已保留恢复文件。可以在访达中查看，或稍后重试。',
          buttons: ['继续', '在访达中显示'],
          cancelId: 0,
        });
        if (answer.response === 1) shell.showItemInFolder(snapshot.path);
      }
    }
  } catch (err) {
    console.error('Cannot read recovery folder', err);
    if (!win.isDestroyed()) dialog.showErrorBox('无法读取恢复目录', getRecoveryDir());
  } finally {
    recoveryDialogOpen = false;
  }
}

function getRecentFilePath(): string {
  return path.join(app.getPath('userData'), 'recent-files.json');
}

function getSavePrefsPath(): string {
  return path.join(app.getPath('userData'), 'save-preferences.json');
}

function loadLastSaveDir(): string | null {
  try {
    const raw = fs.readFileSync(getSavePrefsPath(), 'utf-8');
    const parsed = JSON.parse(raw) as { lastSaveDir?: string };
    if (parsed?.lastSaveDir && fs.existsSync(parsed.lastSaveDir) && fs.statSync(parsed.lastSaveDir).isDirectory()) {
      return parsed.lastSaveDir;
    }
    return null;
  } catch {
    return null;
  }
}

function rememberLastSaveDir(dirPath: string): void {
  try {
    fs.mkdirSync(path.dirname(getSavePrefsPath()), { recursive: true });
    fs.writeFileSync(getSavePrefsPath(), JSON.stringify({ lastSaveDir: dirPath }, null, 2), 'utf-8');
  } catch {
    // Non-fatal
  }
}

function loadRecentFiles(): RecentItem[] {
  try {
    const raw = fs.readFileSync(getRecentFilePath(), 'utf-8');
    const list: RecentItem[] = JSON.parse(raw);
    if (!Array.isArray(list)) return [];
    const seen = new Set<string>();
    return list
      .filter(item => typeof item?.path === 'string' && /\.doc[xm]$/i.test(item.path)
        && typeof item.openedAt === 'string' && Number.isFinite(Date.parse(item.openedAt)))
      .sort((a, b) => Date.parse(b.openedAt) - Date.parse(a.openedAt))
      .filter(({ path: file }) => {
        if (seen.has(file) || !fs.existsSync(file)) return false;
        seen.add(file);
        return true;
      })
      .slice(0, 14)
      .map(item => ({ ...item, name: path.basename(item.path) }));
  } catch {
    return [];
  }
}

function recordRecentFile(filePath: string): void {
  const existing = loadRecentFiles().filter((i) => i.path !== filePath);
  existing.unshift({
    path: filePath,
    name: path.basename(filePath),
    openedAt: new Date().toISOString(),
  });
  try {
    fs.mkdirSync(path.dirname(getRecentFilePath()), { recursive: true });
    fs.writeFileSync(getRecentFilePath(), JSON.stringify(existing.slice(0, 14), null, 2), 'utf-8');
  } catch {
    // Non-fatal
  }
}

function getActiveTab(): OpenTab | null {
  if (!activeTabId) return null;
  return openTabs.get(activeTabId) ?? null;
}

function toSessionPayload(tab: OpenTab): SessionStatePayload {
  return {
    tabId: tab.tabId,
    filePath: tab.filePath,
    document: tab.session.getDocument(),
    changes: tab.session.getChanges(),
    isDirty: tab.recovery.dirty,
    canUndo: tab.session.canUndo(),
    canRedo: tab.session.canRedo(),
    lastSaveReport: tab.lastSaveReport,
    lastSavedPath: tab.lastSavedPath,
    hasOnlyOffice,
  };
}

function getWorkspacePayload(): WorkspaceStatePayload {
  const tabs: TabSummary[] = [];
  for (const id of tabOrder) {
    const tab = openTabs.get(id);
    if (!tab) continue;
    tabs.push({
      tabId: tab.tabId,
      fileName: tab.session.getDocument().fileName,
      filePath: tab.filePath,
      isDirty: tab.recovery.dirty,
    });
  }
  const active = getActiveTab();
  return {
    tabs,
    activeTabId: active?.tabId ?? null,
    activeSession: active ? toSessionPayload(active) : null,
  };
}

function addTab(
  session: IntactDocxSession,
  filePath: string | null,
  source?: Snapshot,
): WorkspaceStatePayload {
  getActiveTab()?.recovery.commitDraft();
  const tabId = `tab-${tabSeq++}`;
  openTabs.set(tabId, {
    tabId,
    session,
    recovery: newRecovery(session, source),
    filePath,
    lastSaveReport: null,
    lastSavedPath: null,
  });
  tabOrder.push(tabId);
  activeTabId = tabId;
  return getWorkspacePayload();
}

function openDocxFromPath(filePath: string): WorkspaceStatePayload {
  // Reuse existing tab if this file is already open
  for (const tab of openTabs.values()) {
    if (tab.filePath === filePath) {
      if (activeTabId !== tab.tabId) getActiveTab()?.recovery.commitDraft();
      recordRecentFile(filePath);
      activeTabId = tab.tabId;
      return getWorkspacePayload();
    }
  }

  const bytes = new Uint8Array(fs.readFileSync(filePath));
  const author = os.userInfo().username || 'Zroddoc';
  const session = IntactDocxSession.fromBuffer(bytes, {
    fileName: path.basename(filePath),
    installedFonts,
    author,
  });
  recordRecentFile(filePath);
  return addTab(session, filePath);
}

function newBlankDocument(): WorkspaceStatePayload {
  const session = IntactDocxSession.fromBuffer(createBlankDocx(), {
    fileName: `未命名文档-${tabSeq}.docx`,
    installedFonts,
    author: os.userInfo().username || 'Zroddoc',
  });
  return addTab(session, null);
}

function saveTabToPath(
  tab: OpenTab,
  destPath: string,
): { workspace: WorkspaceStatePayload; report: SaveVerificationReport } {
  if (path.resolve(destPath) === tab.recovery.path) {
    throw new Error('请选择恢复副本以外的保存位置');
  }
  tab.recovery.commitDraft();
  const { bytes, report } = tab.session.exportAndVerify();
  if (!report.validZip || !report.untouchedSha256Verified || report.xmlErrors.length > 0) {
    throw new Error(`无损校验未通过，已中止写入以保护原文件：\n${report.xmlErrors.join('\n')}`);
  }
  writeAtomic(destPath, bytes);
  tab.lastSaveReport = report;
  tab.lastSavedPath = destPath;
  tab.filePath = destPath;
  recordRecentFile(destPath);

  tab.session.markSaved(path.basename(destPath), bytes.byteLength);
  rememberLastSaveDir(path.dirname(destPath));
  tab.recovery.clear();
  tab.recovery = newRecovery(tab.session);
  return { workspace: getWorkspacePayload(), report };
}

async function saveTabAs(
  tab: OpenTab,
): Promise<{ workspace: WorkspaceStatePayload; report: SaveVerificationReport } | null> {
  if (!mainWindow) return null;
  const doc = tab.session.getDocument();
  const ext = doc.saveExtension;
  const baseName = doc.fileName.replace(/(?:\.doc[xm])+$/i, '');
  const defaultPath = tab.filePath
    ? path.join(path.dirname(tab.filePath), `${baseName}-已无损修改.${ext}`)
    : path.join(app.getPath('desktop'), `${baseName}.${ext}`);

  const res = await dialog.showSaveDialog(mainWindow, {
    title: '另存为无损 Word 文档',
    defaultPath,
    filters: [{ name: ext === 'docm' ? '启用宏的 Word 文档' : 'Word 文档', extensions: [ext] }],
  });
  if (res.canceled || !res.filePath) return null;

  // A typed suffix and the one added by the native dialog can both be present.
  const suffix = res.filePath.match(/(?:\.doc[xm])+$/i)?.[0] ?? '';
  const finalPath = suffix.toLowerCase() === `.${ext}` ? res.filePath
    : res.filePath.slice(0, res.filePath.length - suffix.length) + `.${ext}`;
  // The native overwrite confirmation only covers the path the dialog returned.
  if (finalPath !== res.filePath && fs.existsSync(finalPath)) {
    if (!mainWindow) return null;
    const choice = await dialog.showMessageBox(mainWindow, {
      type: 'warning',
      message: `「${path.basename(finalPath)}」已存在，要替换它吗？`,
      detail: `为保留文档格式，扩展名已调整为 .${ext}。替换后将覆盖以下文件。\n${finalPath}`,
      buttons: ['取消', '替换'],
      defaultId: 0,
      cancelId: 0,
    });
    if (choice.response !== 1) return null;
  }
  return saveTabToPath(tab, finalPath);
}

async function saveTabDefault(
  tab: OpenTab,
): Promise<{ workspace: WorkspaceStatePayload; report: SaveVerificationReport } | null> {
  // An older build may have written a macro-enabled package under a .docx name.
  // Save to a correctly named copy instead of overwriting the mislabeled original.
  if (tab.filePath &&
      path.extname(tab.filePath).toLowerCase() === `.${tab.session.getDocument().saveExtension}`) {
    return saveTabToPath(tab, tab.filePath);
  }
  return await saveTabAs(tab);
}

async function confirmAndCloseTab(tabId: string): Promise<WorkspaceStatePayload> {
  const tab = openTabs.get(tabId);
  if (!tab) return getWorkspacePayload();

  if (tab.recovery.dirty && mainWindow) {
    const fileName = tab.session.getDocument().fileName;
    const choice = await dialog.showMessageBox(mainWindow, {
      type: 'warning',
      buttons: ['无损保存并关闭', '不保存直接关闭', '取消'],
      defaultId: 0,
      cancelId: 2,
      message: `「${fileName}」有未保存的修改`,
      detail: '如果不保存，当前标签页中的编辑内容将会丢失。',
    });
    if (choice.response === 2) {
      return getWorkspacePayload();
    }
    if (choice.response === 0) {
      const saved = await saveTabDefault(tab);
      if (!saved) return getWorkspacePayload(); // user cancelled Save As
    }
  }

  tab.recovery.clear();
  openTabs.delete(tabId);
  const idx = tabOrder.indexOf(tabId);
  if (idx !== -1) tabOrder.splice(idx, 1);

  if (activeTabId === tabId) {
    activeTabId = tabOrder[Math.max(0, idx - 1)] ?? tabOrder[0] ?? null;
  }
  return getWorkspacePayload();
}

function createWindow(startup = false): void {
  let forceQuitConfirmed = false;
  let confirmingClose = false;
  mainWindow = new BrowserWindow({
    width: 1400,
    height: 900,
    minWidth: 1000,
    minHeight: 640,
    title: 'Zroddoc',
    titleBarStyle: 'hiddenInset',
    trafficLightPosition: { x: 16, y: 15 },
    backgroundColor: '#F3F4F6',
    webPreferences: {
      preload: path.join(__dirname, 'preload.cjs'),
      contextIsolation: true,
      nodeIntegration: false,
      spellcheck: false,
    },
  });

  const devUrl = process.env.VITE_DEV_SERVER_URL;
  if (devUrl) {
    void mainWindow.loadURL(devUrl);
  } else {
    void mainWindow.loadFile(path.join(__dirname, '../dist/index.html'));
  }

  rendererReady = false;
  mainWindow.webContents.on('did-start-loading', () => {
    rendererReady = false;
  });

  mainWindow.webContents.on('did-finish-load', () => {
    if (pendingOpenPaths.length > 0) {
      flushPendingOpens();
    }
  });

  const win = mainWindow;
  win.webContents.on('render-process-gone', async (_event, details) => {
    if (details.reason === 'clean-exit' || forceQuitConfirmed || win.isDestroyed()) return;
    // The main process still owns the tabs. Restore the active input before remounting React.
    for (const { recovery } of openTabs.values()) {
      try {
        recovery.commitDraft();
      } catch (err) {
        console.error('Could not commit the interrupted paragraph', err);
      }
      recovery.flush();
    }
    await dialog.showMessageBox(win, {
      type: 'warning',
      message: '编辑窗口意外中断',
      detail: '重新加载后会重新显示已打开的文档。请检查最近的修改并保存。',
      buttons: ['重新加载'],
    });
    if (!win.isDestroyed()) win.reload();
  });
  if (startup) mainWindow.webContents.once('did-finish-load', () => void offerRecovery(true));

  // Unsaved-changes guard on window close
  mainWindow.on('close', (e) => {
    if (forceQuitConfirmed) return;
    const dirtyTabs = Array.from(openTabs.values()).filter((t) => t.recovery.dirty);
    if (dirtyTabs.length === 0) return;

    e.preventDefault();
    if (confirmingClose) return;
    confirmingClose = true;
    const names = dirtyTabs.map((t) => `· ${t.session.getDocument().fileName}`).join('\n');
    void dialog
      .showMessageBox(mainWindow!, {
        type: 'warning',
        buttons: ['返回保存', quitRequested ? '放弃全部修改并退出' : '放弃全部修改并关闭窗口'],
        defaultId: 0,
        cancelId: 0,
        message: `还有 ${dirtyTabs.length} 个文档未保存`,
        detail: `${names}\n\n为防止丢失修改，建议返回逐个无损保存。`,
      })
      .then((res) => {
        if (res.response === 1) {
          for (const t of dirtyTabs) t.recovery.clear();
          forceQuitConfirmed = true;
          // preventDefault cancelled the original app.quit(). Resume it only
          // after explicit discard. A red window button closes just the window.
          if (quitRequested) app.quit();
          else win.close();
        } else {
          quitRequested = false;
        }
      }).catch(error => {
        quitRequested = false;
        console.error('无法确认关闭文档', error);
      }).finally(() => { confirmingClose = false; });
  });

  mainWindow.on('closed', () => {
    // macOS can stay alive without windows. Do not recreate discarded snapshots.
    for (const tab of openTabs.values()) tab.recovery.flush();
    openTabs.clear();
    tabOrder.length = 0;
    activeTabId = null;
    rendererReady = false;
    mainWindow = null;
  });
}

function buildAppMenu(): void {
  const sendCmd = (cmd: string) => {
    mainWindow?.webContents.send('menu:command', cmd);
  };

  const template: Electron.MenuItemConstructorOptions[] = [
    {
      label: app.name,
      submenu: [
        { role: 'about', label: '关于 Zroddoc' },
        { label: '设置…', accelerator: 'CmdOrCtrl+,', click: () => sendCmd('settings') },
        { type: 'separator' },
        { role: 'hide', label: '隐藏 Zroddoc' },
        { role: 'hideOthers', label: '隐藏其他' },
        { role: 'unhide', label: '全部显示' },
        { type: 'separator' },
        { role: 'quit', label: '退出 Zroddoc' },
      ],
    },
    {
      label: '文件',
      submenu: [
        { label: '新建空白 Word 文档', accelerator: 'CmdOrCtrl+N', click: () => sendCmd('new-blank') },
        { type: 'separator' },
        { label: '打开 Word 文档…', accelerator: 'CmdOrCtrl+O', click: () => sendCmd('open') },
        { label: '恢复未保存的文档…', click: () => void offerRecovery(false) },
        { type: 'separator' },
        { label: '无损保存', accelerator: 'CmdOrCtrl+S', click: () => sendCmd('save') },
        { label: '另存为无损副本…', accelerator: 'CmdOrCtrl+Shift+S', click: () => sendCmd('save-as') },
        { label: '导出 PDF…', accelerator: 'CmdOrCtrl+P', click: () => sendCmd('export-pdf') },
        { type: 'separator' },
        { label: '关闭当前标签页', accelerator: 'CmdOrCtrl+W', click: () => sendCmd('close-tab') },
      ],
    },
    {
      label: '编辑',
      submenu: [
        { label: '撤销文档修改', accelerator: 'CmdOrCtrl+Z', click: () => sendCmd('undo') },
        { label: '重做文档修改', accelerator: 'CmdOrCtrl+Shift+Z', click: () => sendCmd('redo') },
        { type: 'separator' },
        { role: 'cut', label: '剪切' },
        { role: 'copy', label: '拷贝' },
        { role: 'paste', label: '粘贴' },
        { label: '全选', accelerator: 'CmdOrCtrl+A', click: () => sendCmd('selectAll') },
        { type: 'separator' },
        { label: '查找与无损替换…', accelerator: 'CmdOrCtrl+F', click: () => sendCmd('find') },
      ],
    },
    {
      label: '视图',
      submenu: [
        { label: '切换分页纸张 / 连续卷轴视图', click: () => sendCmd('toggle-page-view') },
        { label: '只看内容（专注阅读模式）', accelerator: 'CmdOrCtrl+Shift+F', click: () => sendCmd('toggle-reading-mode') },
        { label: '显示 / 隐藏标尺', click: () => sendCmd('toggle-ruler') },
        { type: 'separator' },
        { label: '放大视图', accelerator: 'CmdOrCtrl+=', click: () => sendCmd('zoom-in') },
        { label: '缩小视图', accelerator: 'CmdOrCtrl+-', click: () => sendCmd('zoom-out') },
        { label: '实际大小 (100%)', accelerator: 'CmdOrCtrl+0', click: () => sendCmd('zoom-reset') },
        { type: 'separator' },
        { label: '切换左侧大纲', accelerator: 'CmdOrCtrl+\\', click: () => sendCmd('toggle-left') },
        { label: '切换右侧体检面板', accelerator: 'CmdOrCtrl+Shift+\\', click: () => sendCmd('toggle-right') },
        { type: 'separator' },
        { role: 'togglefullscreen', label: '切换全屏', accelerator: 'Control+Command+F' },
        { role: 'toggleDevTools', label: '开发者工具' },
      ],
    },
    {
      label: '窗口',
      submenu: [
        { role: 'minimize', label: '最小化' },
        { role: 'zoom', label: '缩放' },
        { role: 'front', label: '前置全部窗口' },
      ],
    },
  ];

  Menu.setApplicationMenu(Menu.buildFromTemplate(template));
}

function registerIpcHandlers(): void {
  ipcMain.handle('doc:get-recent', () => loadRecentFiles());
  ipcMain.handle('doc:get-workspace', () => {
    rendererReady = true;
    const opened = flushPendingOpens();
    return opened ?? getWorkspacePayload();
  });
  ipcMain.handle('doc:import-fonts', async () => {
    if (!mainWindow || process.platform !== 'darwin') return false;
    const selection = await dialog.showOpenDialog(mainWindow, {
      title: '导入有使用授权的字体',
      buttonLabel: '用字体册安装',
      properties: ['openFile', 'multiSelections'],
      filters: [{ name: '字体', extensions: ['ttf', 'ttc', 'otf', 'otc'] }],
    });
    if (selection.canceled || !selection.filePaths.length) return false;
    await openInFontBook(selection.filePaths);
    return true;
  });
  ipcMain.handle('doc:refresh-fonts', async () => {
    const changed = await refreshFonts();
    return { installedFonts: installedFonts ?? [], workspace: changed ? getWorkspacePayload() : null };
  });
  ipcMain.handle('doc:get-system-info', () => ({
    username: os.userInfo().username || 'Zroddoc',
    hasOnlyOffice,
  }));

  ipcMain.handle('doc:open-dialog', async (_event, place?: string) => {
    if (!mainWindow) return null;
    const result = await dialog.showOpenDialog(mainWindow, {
      title: '选择 Word 文档（.docx 或 .docm）',
      defaultPath: place === 'desktop' || place === 'documents' || place === 'downloads'
        ? app.getPath(place) : undefined,
      properties: ['openFile', 'multiSelections'],
      filters: [{ name: 'Word 文档', extensions: ['docx', 'docm'] }],
    });
    if (result.canceled || result.filePaths.length === 0) return null;
    let ws = getWorkspacePayload();
    for (const p of result.filePaths) {
      ws = openDocxFromPath(p);
    }
    return ws;
  });

  ipcMain.handle('doc:open-path', (_evt, filePath: string) => {
    if (!filePath || !/\.(docx|docm)$/i.test(filePath)) {
      throw new Error('v0.1 支持 .docx / .docm（带宏文档也会原样保留 VBA 宏）');
    }
    return openDocxFromPath(filePath);
  });

  ipcMain.handle('doc:new-blank', newBlankDocument);

  ipcMain.handle('doc:switch-tab', (_evt, tabId: string) => {
    if (openTabs.has(tabId) && activeTabId !== tabId) {
      getActiveTab()?.recovery.commitDraft();
      activeTabId = tabId;
    }
    return getWorkspacePayload();
  });

  ipcMain.handle('doc:close-tab', async (_evt, tabId?: string) => {
    const id = tabId ?? activeTabId;
    if (!id) return getWorkspacePayload();
    return await confirmAndCloseTab(id);
  });

  ipcMain.on('doc:recovery-draft', (event, tabId: string, draft: ParagraphDraft | null) => {
    if (event.sender !== mainWindow?.webContents || tabId !== activeTabId) return;
    if (draft && draft.type !== 'editParagraphText') return;
    openTabs.get(tabId)?.recovery.setDraft(draft);
  });

  ipcMain.handle('doc:apply-edit', (_evt, op: EditOperation) => {
    const tab = getActiveTab();
    if (!tab) throw new Error('当前没有打开的文档');
    const result = tab.session.applyEdit(op);
    if (op.type === 'editParagraphText') tab.recovery.setDraft(null);
    else if (result.changed) tab.recovery.changed();
    return { ...result, workspace: getWorkspacePayload() };
  });

  // Renderer resolves which editor owns focus. Keep native clipboard and
  // undo operations scoped to the main window and a small fixed command set.
  ipcMain.on('editor:native', (event, cmd: string) => {
    if (event.sender !== mainWindow?.webContents || event.senderFrame !== event.sender.mainFrame) return;
    switch (cmd) {
      case 'paste': event.sender.paste(); break;
      case 'cut': event.sender.cut(); break;
      case 'copy': event.sender.copy(); break;
      case 'selectAll': event.sender.selectAll(); break;
      case 'undo': event.sender.undo(); break;
      case 'redo': event.sender.redo(); break;
    }
  });

  ipcMain.handle('doc:undo', () => {
    const tab = getActiveTab();
    if (tab) {
      tab.recovery.commitDraft();
      if (tab.session.undo()) tab.recovery.changed();
    }
    return getWorkspacePayload();
  });

  ipcMain.handle('doc:redo', () => {
    const tab = getActiveTab();
    if (tab) {
      tab.recovery.commitDraft();
      if (tab.session.redo()) tab.recovery.changed();
    }
    return getWorkspacePayload();
  });

  ipcMain.handle('doc:reset-all', () => {
    const tab = getActiveTab();
    if (tab) {
      tab.recovery.setDraft(null);
      tab.session.resetAllChanges();
      tab.recovery.changed();
    }
    return getWorkspacePayload();
  });

  ipcMain.handle('doc:save', async () => {
    const tab = getActiveTab();
    if (!tab) throw new Error('当前没有打开的文档');
    return await saveTabDefault(tab);
  });

  ipcMain.handle('doc:save-as', async () => {
    const tab = getActiveTab();
    if (!tab) throw new Error('当前没有打开的文档');
    return await saveTabAs(tab);
  });

  ipcMain.handle('doc:get-save-defaults', () => {
    const tab = getActiveTab();
    if (!tab) throw new Error('当前没有打开的文档');
    const doc = tab.session.getDocument();
    const ext = doc.saveExtension;
    const suggestedBaseName = doc.fileName.replace(/(?:\.doc[xm])+$/i, '');
    const lastDir = loadLastSaveDir();
    const desktopDir = app.getPath('desktop');
    const docsDir = app.getPath('documents');
    const downloadsDir = app.getPath('downloads');
    const currentDir = tab.filePath ? path.dirname(tab.filePath) : null;
    const defaultDir =
      (currentDir && fs.existsSync(currentDir) ? currentDir : null) ??
      lastDir ??
      desktopDir;

    const seen = new Set<string>();
    const quickDirs: Array<{ label: string; path: string }> = [];
    const pushDir = (label: string, dirPath: string | null) => {
      if (!dirPath) return;
      const resolved = path.resolve(dirPath);
      if (seen.has(resolved) || !fs.existsSync(resolved)) return;
      seen.add(resolved);
      quickDirs.push({ label, path: resolved });
    };
    pushDir('原文件位置', currentDir);
    pushDir('上次保存位置', lastDir);
    pushDir('桌面', desktopDir);
    pushDir('文稿', docsDir);
    pushDir('下载', downloadsDir);

    return {
      defaultDir,
      currentFilePath: tab.filePath,
      suggestedBaseName,
      extension: ext,
      quickDirs,
    };
  });

  ipcMain.handle('doc:choose-save-dir', async (_evt, currentDir?: string) => {
    if (!mainWindow) return null;
    const fallback = currentDir && fs.existsSync(currentDir) ? currentDir : app.getPath('desktop');
    const picked = await dialog.showOpenDialog(mainWindow, {
      title: '选择文档保存路径',
      defaultPath: fallback,
      properties: ['openDirectory', 'createDirectory'],
    });
    if (picked.canceled || picked.filePaths.length === 0) return null;
    return picked.filePaths[0];
  });

  ipcMain.handle('doc:save-to-custom-path', async (_evt, dirInput: string, baseNameInput: string) => {
    const tab = getActiveTab();
    if (!tab) throw new Error('当前没有打开的文档');
    const doc = tab.session.getDocument();
    const { dirPath, fileName, fullPath } = resolveCustomSaveTarget(
      dirInput,
      baseNameInput,
      doc.saveExtension,
      os.homedir(),
    );

    if (fs.existsSync(dirPath)) {
      if (!fs.statSync(dirPath).isDirectory()) {
        throw new Error('所选保存路径不是文件夹，请重新选择');
      }
    } else {
      fs.mkdirSync(dirPath, { recursive: true });
    }

    const sameAsCurrent =
      tab.filePath && path.resolve(tab.filePath) === path.resolve(fullPath);
    if (!sameAsCurrent && fs.existsSync(fullPath) && mainWindow) {
      const choice = await dialog.showMessageBox(mainWindow, {
        type: 'warning',
        message: `「${fileName}」已存在，要替换它吗？`,
        detail: `目标路径已有同名文件，替换后将覆盖原内容：\n${fullPath}`,
        buttons: ['取消', '替换'],
        defaultId: 0,
        cancelId: 0,
      });
      if (choice.response !== 1) return null;
    }

    return saveTabToPath(tab, fullPath);
  });

  ipcMain.handle('doc:pick-and-insert-image', async (_evt, targetId: string) => {
    const tab = getActiveTab();
    if (!tab || !mainWindow) return null;
    const picked = await dialog.showOpenDialog(mainWindow, {
      title: '选择要无损插入的图片',
      properties: ['openFile'],
      filters: [{ name: '图片文件', extensions: ['png', 'jpg', 'jpeg', 'webp', 'gif'] }],
    });
    if (picked.canceled || picked.filePaths.length === 0) return null;
    const imgPath = picked.filePaths[0];
    const buf = fs.readFileSync(imgPath);
    const img = nativeImage.createFromBuffer(buf);
    const size = img.getSize();
    const rawExt = path.extname(imgPath).replace(/^\./, '').toLowerCase();
    const ext = (['png', 'jpg', 'jpeg', 'webp', 'gif'].includes(rawExt) ? rawExt : 'png') as
      | 'png'
      | 'jpg'
      | 'jpeg'
      | 'webp'
      | 'gif';

    const res = tab.session.applyEdit({
      type: 'insertImageAfter',
      targetId,
      bytes: new Uint8Array(buf),
      ext,
      widthPx: size.width || 360,
      heightPx: size.height || 240,
      alt: path.basename(imgPath),
    });
    if (res.changed) tab.recovery.changed();
    return { ...res, workspace: getWorkspacePayload() };
  });

  ipcMain.handle('doc:export-pdf', async () => {
    const tab = getActiveTab();
    if (!tab || !mainWindow) return null;
    const doc = tab.session.getDocument();
    const baseName = doc.fileName.replace(/\.(docx|docm)$/i, '');
    const defaultPath = tab.filePath
      ? path.join(path.dirname(tab.filePath), `${baseName}.pdf`)
      : path.join(app.getPath('desktop'), `${baseName}.pdf`);

    const saveRes = await dialog.showSaveDialog(mainWindow, {
      title: '导出 PDF 文档',
      defaultPath,
      filters: [{ name: 'PDF 文档', extensions: ['pdf'] }],
    });
    if (saveRes.canceled || !saveRes.filePath) return null;
    const finalPdfPath = saveRes.filePath.toLowerCase().endsWith('.pdf')
      ? saveRes.filePath
      : `${saveRes.filePath}.pdf`;

    const pdfBuf = await mainWindow.webContents.printToPDF({
      printBackground: true,
      preferCSSPageSize: true,
      margins: { top: 0, bottom: 0, left: 0, right: 0 },
    });
    writeAtomic(finalPdfPath, pdfBuf);
    shell.showItemInFolder(finalPdfPath);
    return { pdfPath: finalPdfPath };
  });

  ipcMain.handle('doc:reveal-in-finder', (_evt, targetPath?: string) => {
    const tab = getActiveTab();
    const p = targetPath || tab?.lastSavedPath || tab?.filePath;
    if (p && fs.existsSync(p)) shell.showItemInFolder(p);
  });

  ipcMain.handle('doc:open-in-onlyoffice', async (_evt, targetPath?: string) => {
    const tab = getActiveTab();
    const p = targetPath || tab?.lastSavedPath || tab?.filePath;
    if (!p || !fs.existsSync(p)) return false;
    const { execFile } = await import('node:child_process');
    return new Promise<boolean>((resolve) => {
      execFile('open', ['-a', '/Applications/ONLYOFFICE.app', p], (err) => {
        resolve(!err);
      });
    });
  });

  ipcMain.handle('doc:open-external-url', async (_evt, url: string) => {
    if (/^(https?:|mailto:)/i.test(url)) {
      await shell.openExternal(url);
      return true;
    }
    return false;
  });
}

app.on('open-file', (event, filePath) => {
  event.preventDefault();
  queueExternalOpen(filePath);
});

// A second instance must never offer to discard a running instance's snapshots.
if (!app.requestSingleInstanceLock()) {
  app.quit();
} else {
  app.on('second-instance', (_event, commandLine) => {
    queueDocxArgs(commandLine);
    if (!mainWindow && appReady) createWindow();
    focusMainWindow();
  });
  app.whenReady().then(() => {
    appReady = true;
    buildAppMenu();
    registerIpcHandlers();
    queueDocxArgs(process.argv);
    createWindow(true);

    app.on('activate', () => {
      if (BrowserWindow.getAllWindows().length === 0) createWindow();
    });
  });
}

app.on('window-all-closed', () => {
  if (process.platform !== 'darwin') app.quit();
});

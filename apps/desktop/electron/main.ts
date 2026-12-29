import { app, BrowserWindow, dialog, ipcMain, Menu, nativeImage, shell } from 'electron';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { listSnapshots, openSnapshot, TabRecovery, type ParagraphDraft, type Snapshot } from './recovery.js';
import { resolveCustomSaveTarget } from './saveTarget.js';
import {
  createNewDocx,
  createSampleDocx,
  IntactDocxSession,
  type ChangeRecord,
  type DocxDocumentModel,
  type DocxTemplateKind,
  type EditOperation,
  type SaveVerificationReport,
} from '@intact-office/core';

export interface SessionStatePayload {
  tabId: string;
  filePath: string | null;
  isSample: boolean;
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
  isSample: boolean;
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
  isSample: boolean;
  lastSaveReport: SaveVerificationReport | null;
  lastSavedPath: string | null;
}

interface RecentItem {
  path: string;
  name: string;
  openedAt: string;
}

let mainWindow: BrowserWindow | null = null;
const openTabs = new Map<string, OpenTab>();
const tabOrder: string[] = [];
let activeTabId: string | null = null;
let tabSeq = 1;
let pendingOpenPath: string | null = null;
let recoveryDialogOpen = false;

const hasOnlyOffice = fs.existsSync('/Applications/ONLYOFFICE.app');

function collectInstalledMacFonts(): string[] {
  const dirs = [
    '/System/Library/Fonts',
    '/System/Library/Fonts/Supplemental',
    '/Library/Fonts',
    path.join(os.homedir(), 'Library/Fonts'),
  ];
  const names = new Set<string>();
  const fileMap: Array<[RegExp, string[]]> = [
    [/arial/i, ['Arial']],
    [/times\s*new\s*roman/i, ['Times New Roman']],
    [/calibri/i, ['Calibri', 'Calibri Light']],
    [/cambria/i, ['Cambria', 'Cambria Math']],
    [/consolas/i, ['Consolas']],
    [/simsun|nsimsun/i, ['SimSun', '宋体', 'NSimSun', '新宋体']],
    [/simhei/i, ['SimHei', '黑体']],
    [/msyh|yahei/i, ['Microsoft YaHei', '微软雅黑', 'Microsoft YaHei UI']],
    [/deng/i, ['DengXian', '等线']],
    [/kaiti|simkai/i, ['KaiTi', '楷体', '楷体_GB2312']],
    [/fangsong|simfang/i, ['FangSong', '仿宋', '仿宋_GB2312']],
    [/pingfang/i, ['PingFang SC', '苹方']],
    [/songti/i, ['Songti SC']],
    [/helvetica/i, ['Helvetica', 'Helvetica Neue']],
    [/georgia/i, ['Georgia']],
    [/verdana/i, ['Verdana']],
    [/tahoma/i, ['Tahoma']],
  ];

  for (const dir of dirs) {
    try {
      if (!fs.existsSync(dir)) continue;
      for (const entry of fs.readdirSync(dir)) {
        const stem = entry.replace(/\.(ttf|otf|ttc|dfont)$/i, '');
        names.add(stem);
        for (const [re, mapped] of fileMap) {
          if (re.test(entry)) {
            for (const m of mapped) names.add(m);
          }
        }
      }
    } catch {
      // Ignore inaccessible font folders
    }
  }
  return Array.from(names);
}

const installedFonts = collectInstalledMacFonts();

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
        const workspace = addTab(session, null, false, snapshot);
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
    const list = JSON.parse(raw) as RecentItem[];
    return list.filter((item) => item?.path && fs.existsSync(item.path)).slice(0, 14);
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
    isSample: tab.isSample,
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
      isSample: tab.isSample,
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
  isSample: boolean,
  source?: Snapshot,
): WorkspaceStatePayload {
  getActiveTab()?.recovery.commitDraft();
  const tabId = `tab-${tabSeq++}`;
  openTabs.set(tabId, {
    tabId,
    session,
    recovery: newRecovery(session, source),
    filePath,
    isSample,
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
      activeTabId = tab.tabId;
      return getWorkspacePayload();
    }
  }

  const bytes = new Uint8Array(fs.readFileSync(filePath));
  const author = os.userInfo().username || 'IntactOffice';
  const session = IntactDocxSession.fromBuffer(bytes, {
    fileName: path.basename(filePath),
    installedFonts,
    author,
  });
  recordRecentFile(filePath);
  return addTab(session, filePath, false);
}

function openSampleDocx(): WorkspaceStatePayload {
  const bytes = createSampleDocx();
  const author = os.userInfo().username || 'IntactOffice';
  const session = IntactDocxSession.fromBuffer(bytes, {
    fileName: 'IntactOffice-示例评审报告.docx',
    installedFonts,
    author,
  });
  return addTab(session, null, true);
}

function createNewFromTemplate(template: DocxTemplateKind): WorkspaceStatePayload {
  const bytes = createNewDocx(template);
  const author = os.userInfo().username || 'IntactOffice';
  const nameMap: Record<DocxTemplateKind, string> = {
    blank: `未命名文档-${tabSeq}.docx`,
    thesis: `学术论文模板-${tabSeq}.docx`,
    report: `项目汇报模板-${tabSeq}.docx`,
  };
  const session = IntactDocxSession.fromBuffer(bytes, {
    fileName: nameMap[template],
    installedFonts,
    author,
  });
  return addTab(session, null, true);
}

function atomicWriteFile(destPath: string, data: Uint8Array): void {
  const dir = path.dirname(destPath);
  const tmpPath = path.join(dir, `.intactoffice-tmp-${process.pid}-${Date.now()}.tmp`);
  fs.writeFileSync(tmpPath, data);
  fs.renameSync(tmpPath, destPath);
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
  atomicWriteFile(destPath, bytes);
  tab.lastSaveReport = report;
  tab.lastSavedPath = destPath;
  tab.filePath = destPath;
  tab.isSample = false;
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
  if (tab.filePath && !tab.isSample &&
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
    title: 'IntactOffice',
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

  mainWindow.webContents.on('did-finish-load', () => {
    if (pendingOpenPath && fs.existsSync(pendingOpenPath)) {
      try {
        const ws = openDocxFromPath(pendingOpenPath);
        mainWindow?.webContents.send('doc:external-opened', ws);
      } catch {
        // Ignore invalid pending file
      }
      pendingOpenPath = null;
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
        buttons: ['返回保存', '放弃全部修改并退出'],
        defaultId: 0,
        cancelId: 0,
        message: `还有 ${dirtyTabs.length} 个文档未保存`,
        detail: `${names}\n\n为防止丢失修改，建议返回逐个无损保存。`,
      })
      .then((res) => {
        if (res.response === 1) {
          for (const t of dirtyTabs) t.recovery.clear();
          forceQuitConfirmed = true;
          mainWindow?.close();
        }
      }).finally(() => { confirmingClose = false; });
  });

  mainWindow.on('closed', () => {
    // macOS can stay alive without windows. Do not recreate discarded snapshots.
    for (const tab of openTabs.values()) tab.recovery.flush();
    openTabs.clear();
    tabOrder.length = 0;
    activeTabId = null;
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
        { role: 'about', label: '关于 IntactOffice' },
        { type: 'separator' },
        { role: 'hide', label: '隐藏 IntactOffice' },
        { role: 'hideOthers', label: '隐藏其他' },
        { role: 'unhide', label: '全部显示' },
        { type: 'separator' },
        { role: 'quit', label: '退出 IntactOffice' },
      ],
    },
    {
      label: '文件',
      submenu: [
        { label: '新建空白 Word 文档', accelerator: 'CmdOrCtrl+N', click: () => sendCmd('new-blank') },
        { label: '新建学术论文模板', click: () => sendCmd('new-thesis') },
        { label: '新建项目汇报模板', click: () => sendCmd('new-report') },
        { type: 'separator' },
        { label: '打开 Word 文档…', accelerator: 'CmdOrCtrl+O', click: () => sendCmd('open') },
        { label: '恢复未保存的文档…', click: () => void offerRecovery(false) },
        { label: '打开内置示例文档', click: () => sendCmd('open-sample') },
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
        { role: 'selectAll', label: '全选' },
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
  ipcMain.handle('doc:get-workspace', () => getWorkspacePayload());
  ipcMain.handle('doc:get-system-info', () => ({
    username: os.userInfo().username || 'IntactOffice',
    hasOnlyOffice,
    installedFontCount: installedFonts.length,
    installedFonts: [...installedFonts].sort((a, b) => a.localeCompare(b)),
  }));

  ipcMain.handle('doc:open-dialog', async () => {
    if (!mainWindow) return null;
    const result = await dialog.showOpenDialog(mainWindow, {
      title: '选择 Word 文档（.docx 或 .docm）',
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

  ipcMain.handle('doc:open-sample', () => openSampleDocx());
  ipcMain.handle('doc:new-template', (_evt, template: DocxTemplateKind) =>
    createNewFromTemplate(template),
  );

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
      tab.session.resetAllChanges();
      tab.recovery.setDraft(null);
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
    const currentDir = tab.filePath && !tab.isSample ? path.dirname(tab.filePath) : null;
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
      currentFilePath: tab.filePath && !tab.isSample ? tab.filePath : null,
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
      Boolean(tab.filePath && !tab.isSample) && path.resolve(tab.filePath!) === path.resolve(fullPath);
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
      pageSize: { width: doc.pageSetup.widthPt / 72, height: doc.pageSetup.heightPt / 72 },
      margins: { top: 0, bottom: 0, left: 0, right: 0 },
    });
    fs.writeFileSync(finalPdfPath, pdfBuf);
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
  if (!/\.(docx|docm)$/i.test(filePath)) return;
  if (mainWindow && !mainWindow.isDestroyed()) {
    try {
      const ws = openDocxFromPath(filePath);
      mainWindow.webContents.send('doc:external-opened', ws);
      mainWindow.show();
    } catch {
      // Ignore
    }
  } else {
    pendingOpenPath = filePath;
  }
});

// A second instance must never offer to discard a running instance's snapshots.
if (!app.requestSingleInstanceLock()) {
  app.quit();
} else {
  app.on('second-instance', () => {
    if (!mainWindow && app.isReady()) createWindow();
    mainWindow?.show();
  });
  app.whenReady().then(() => {
    buildAppMenu();
    registerIpcHandlers();
    createWindow(true);

    app.on('activate', () => {
      if (BrowserWindow.getAllWindows().length === 0) createWindow();
    });
  });
}

app.on('window-all-closed', () => {
  if (process.platform !== 'darwin') app.quit();
});

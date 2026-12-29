import { app, BrowserWindow, dialog, ipcMain, Menu, nativeImage, shell } from 'electron';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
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
let forceQuitConfirmed = false;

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

function clearRecoverySnapshot(tabId: string): void {
  try {
    const p = path.join(getRecoveryDir(), `${tabId}.docx`);
    if (fs.existsSync(p)) fs.unlinkSync(p);
  } catch {
    // Non-fatal
  }
}

function writeRecoverySnapshots(): void {
  try {
    const dir = getRecoveryDir();
    for (const tab of openTabs.values()) {
      if (!tab.session.isDirty()) {
        clearRecoverySnapshot(tab.tabId);
        continue;
      }
      fs.mkdirSync(dir, { recursive: true });
      const { bytes, report } = tab.session.exportAndVerify();
      if (report.validZip && report.xmlErrors.length === 0) {
        fs.writeFileSync(path.join(dir, `${tab.tabId}.docx`), bytes);
      }
    }
  } catch {
    // Non-fatal background recovery snapshot
  }
}

function getRecentFilePath(): string {
  return path.join(app.getPath('userData'), 'recent-files.json');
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
    isDirty: tab.session.isDirty(),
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
      isDirty: tab.session.isDirty(),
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
): WorkspaceStatePayload {
  const tabId = `tab-${tabSeq++}`;
  openTabs.set(tabId, {
    tabId,
    session,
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
  const tmpPath = path.join(dir, `.intactoffice-tmp-${process.pid}-${Date.now()}.docx`);
  fs.writeFileSync(tmpPath, data);
  fs.renameSync(tmpPath, destPath);
}

function saveTabToPath(
  tab: OpenTab,
  destPath: string,
): { workspace: WorkspaceStatePayload; report: SaveVerificationReport } {
  const { bytes, report } = tab.session.exportAndVerify();
  if (!report.validZip || !report.untouchedSha256Verified || report.xmlErrors.length > 0) {
    throw new Error(`无损校验未通过，已中止写入以保护原文件：\n${report.xmlErrors.join('\n')}`);
  }
  atomicWriteFile(destPath, bytes);
  clearRecoverySnapshot(tab.tabId);
  tab.lastSaveReport = report;
  tab.lastSavedPath = destPath;
  tab.filePath = destPath;
  tab.isSample = false;
  recordRecentFile(destPath);

  const author = os.userInfo().username || 'IntactOffice';
  tab.session = IntactDocxSession.fromBuffer(bytes, {
    fileName: path.basename(destPath),
    installedFonts,
    author,
  });
  return { workspace: getWorkspacePayload(), report };
}

async function saveTabAs(
  tab: OpenTab,
): Promise<{ workspace: WorkspaceStatePayload; report: SaveVerificationReport } | null> {
  if (!mainWindow) return null;
  const doc = tab.session.getDocument();
  const baseName = doc.fileName.replace(/\.docx$/i, '');
  const defaultPath = tab.filePath
    ? path.join(path.dirname(tab.filePath), `${baseName}-已无损修改.docx`)
    : path.join(app.getPath('desktop'), `${baseName}.docx`);

  const res = await dialog.showSaveDialog(mainWindow, {
    title: '另存为无损 Word 文档',
    defaultPath,
    filters: [{ name: 'Word 文档', extensions: ['docx'] }],
  });
  if (res.canceled || !res.filePath) return null;
  const finalPath = res.filePath.toLowerCase().endsWith('.docx') ? res.filePath : `${res.filePath}.docx`;
  return saveTabToPath(tab, finalPath);
}

async function saveTabDefault(
  tab: OpenTab,
): Promise<{ workspace: WorkspaceStatePayload; report: SaveVerificationReport } | null> {
  if (tab.filePath && !tab.isSample) {
    return saveTabToPath(tab, tab.filePath);
  }
  return await saveTabAs(tab);
}

async function confirmAndCloseTab(tabId: string): Promise<WorkspaceStatePayload> {
  const tab = openTabs.get(tabId);
  if (!tab) return getWorkspacePayload();

  if (tab.session.isDirty() && mainWindow) {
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

  clearRecoverySnapshot(tabId);
  openTabs.delete(tabId);
  const idx = tabOrder.indexOf(tabId);
  if (idx !== -1) tabOrder.splice(idx, 1);

  if (activeTabId === tabId) {
    activeTabId = tabOrder[Math.max(0, idx - 1)] ?? tabOrder[0] ?? null;
  }
  return getWorkspacePayload();
}

function createWindow(): void {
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

  // Unsaved-changes guard on window close
  mainWindow.on('close', (e) => {
    if (forceQuitConfirmed) return;
    const dirtyTabs = Array.from(openTabs.values()).filter((t) => t.session.isDirty());
    if (dirtyTabs.length === 0) return;

    e.preventDefault();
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
          for (const t of dirtyTabs) clearRecoverySnapshot(t.tabId);
          forceQuitConfirmed = true;
          mainWindow?.close();
        }
      });
  });

  mainWindow.on('closed', () => {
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
        { label: '打开 .docx 文件…', accelerator: 'CmdOrCtrl+O', click: () => sendCmd('open') },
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
      title: '选择 Word (.docx) 文档',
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
    if (openTabs.has(tabId)) activeTabId = tabId;
    return getWorkspacePayload();
  });

  ipcMain.handle('doc:close-tab', async (_evt, tabId?: string) => {
    const id = tabId ?? activeTabId;
    if (!id) return getWorkspacePayload();
    return await confirmAndCloseTab(id);
  });

  ipcMain.handle('doc:apply-edit', (_evt, op: EditOperation) => {
    const tab = getActiveTab();
    if (!tab) throw new Error('当前没有打开的文档');
    const result = tab.session.applyEdit(op);
    return { ...result, workspace: getWorkspacePayload() };
  });

  ipcMain.handle('doc:undo', () => {
    const tab = getActiveTab();
    if (tab) tab.session.undo();
    return getWorkspacePayload();
  });

  ipcMain.handle('doc:redo', () => {
    const tab = getActiveTab();
    if (tab) tab.session.redo();
    return getWorkspacePayload();
  });

  ipcMain.handle('doc:reset-all', () => {
    const tab = getActiveTab();
    if (tab) {
      tab.session.resetAllChanges();
      clearRecoverySnapshot(tab.tabId);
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
      pageSize: 'A4',
      landscape: doc.pageSetup.orientation === 'landscape',
      margins: { marginType: 'none' },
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

app.whenReady().then(() => {
  buildAppMenu();
  registerIpcHandlers();
  createWindow();

  // Periodic background crash-recovery snapshots every 30s
  const recoveryInterval = setInterval(writeRecoverySnapshots, 30_000);
  app.on('will-quit', () => clearInterval(recoveryInterval));

  app.on('activate', () => {
    if (BrowserWindow.getAllWindows().length === 0) createWindow();
  });
});

app.on('window-all-closed', () => {
  if (process.platform !== 'darwin') app.quit();
});

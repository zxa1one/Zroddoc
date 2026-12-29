import { app, BrowserWindow, dialog, ipcMain, Menu, nativeImage, shell } from 'electron';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import {
  createSampleDocx,
  IntactDocxSession,
  type ChangeRecord,
  type DocxDocumentModel,
  type EditOperation,
  type SaveVerificationReport,
} from '@intact-office/core';

export interface SessionStatePayload {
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

interface RecentItem {
  path: string;
  name: string;
  openedAt: string;
}

let mainWindow: BrowserWindow | null = null;
let activeSession: IntactDocxSession | null = null;
let activeFilePath: string | null = null;
let activeIsSample = false;
let lastSaveReport: SaveVerificationReport | null = null;
let lastSavedPath: string | null = null;
let pendingOpenPath: string | null = null;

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

function getRecentFilePath(): string {
  return path.join(app.getPath('userData'), 'recent-files.json');
}

function loadRecentFiles(): RecentItem[] {
  try {
    const raw = fs.readFileSync(getRecentFilePath(), 'utf-8');
    const list = JSON.parse(raw) as RecentItem[];
    return list.filter((item) => item?.path && fs.existsSync(item.path)).slice(0, 12);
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
    fs.writeFileSync(getRecentFilePath(), JSON.stringify(existing.slice(0, 12), null, 2), 'utf-8');
  } catch {
    // Non-fatal
  }
}

function getStatePayload(): SessionStatePayload | null {
  if (!activeSession) return null;
  return {
    filePath: activeFilePath,
    isSample: activeIsSample,
    document: activeSession.getDocument(),
    changes: activeSession.getChanges(),
    isDirty: activeSession.isDirty(),
    canUndo: activeSession.canUndo(),
    canRedo: activeSession.canRedo(),
    lastSaveReport,
    lastSavedPath,
    hasOnlyOffice,
  };
}

function openDocxFromPath(filePath: string): SessionStatePayload {
  const bytes = new Uint8Array(fs.readFileSync(filePath));
  const author = os.userInfo().username || 'IntactOffice';
  activeSession = IntactDocxSession.fromBuffer(bytes, {
    fileName: path.basename(filePath),
    installedFonts,
    author,
  });
  activeFilePath = filePath;
  activeIsSample = false;
  lastSaveReport = null;
  lastSavedPath = null;
  recordRecentFile(filePath);
  return getStatePayload()!;
}

function openSampleDocx(): SessionStatePayload {
  const bytes = createSampleDocx();
  const author = os.userInfo().username || 'IntactOffice';
  activeSession = IntactDocxSession.fromBuffer(bytes, {
    fileName: 'IntactOffice-示例评审报告.docx',
    installedFonts,
    author,
  });
  activeFilePath = null;
  activeIsSample = true;
  lastSaveReport = null;
  lastSavedPath = null;
  return getStatePayload()!;
}

function atomicWriteFile(destPath: string, data: Uint8Array): void {
  const dir = path.dirname(destPath);
  const tmpPath = path.join(dir, `.intactoffice-tmp-${process.pid}-${Date.now()}.docx`);
  fs.writeFileSync(tmpPath, data);
  fs.renameSync(tmpPath, destPath);
}

function saveToPath(destPath: string): { state: SessionStatePayload; report: SaveVerificationReport } {
  if (!activeSession) throw new Error('当前没有打开的文档');
  const { bytes, report } = activeSession.exportAndVerify();
  if (!report.validZip || !report.untouchedSha256Verified || report.xmlErrors.length > 0) {
    throw new Error(`无损校验未通过，已中止写入以保护原文件：\n${report.xmlErrors.join('\n')}`);
  }
  atomicWriteFile(destPath, bytes);
  lastSaveReport = report;
  lastSavedPath = destPath;
  activeFilePath = destPath;
  activeIsSample = false;
  recordRecentFile(destPath);

  // Re-open saved buffer cleanly so next edits diff against the newly saved baseline
  const author = os.userInfo().username || 'IntactOffice';
  activeSession = IntactDocxSession.fromBuffer(bytes, {
    fileName: path.basename(destPath),
    installedFonts,
    author,
  });
  return { state: getStatePayload()!, report };
}

function createWindow(): void {
  mainWindow = new BrowserWindow({
    width: 1360,
    height: 880,
    minWidth: 960,
    minHeight: 620,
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
        const state = openDocxFromPath(pendingOpenPath);
        mainWindow?.webContents.send('doc:external-opened', state);
      } catch {
        // Ignore invalid pending file
      }
      pendingOpenPath = null;
    }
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
        { label: '打开 .docx 文件…', accelerator: 'CmdOrCtrl+O', click: () => sendCmd('open') },
        { label: '打开内置示例文档', click: () => sendCmd('open-sample') },
        { type: 'separator' },
        { label: '无损保存', accelerator: 'CmdOrCtrl+S', click: () => sendCmd('save') },
        { label: '另存为无损副本…', accelerator: 'CmdOrCtrl+Shift+S', click: () => sendCmd('save-as') },
        { label: '导出 PDF…', accelerator: 'CmdOrCtrl+P', click: () => sendCmd('export-pdf') },
        { type: 'separator' },
        { role: 'close', label: '关闭窗口' },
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
  ipcMain.handle('doc:get-state', () => getStatePayload());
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
      properties: ['openFile'],
      filters: [{ name: 'Word 文档', extensions: ['docx'] }],
    });
    if (result.canceled || result.filePaths.length === 0) return null;
    return openDocxFromPath(result.filePaths[0]);
  });

  ipcMain.handle('doc:open-path', (_evt, filePath: string) => {
    if (!filePath || !filePath.toLowerCase().endsWith('.docx')) {
      throw new Error('v0.1 目前支持 .docx 格式文件（v0.2 将支持 .xlsx）');
    }
    return openDocxFromPath(filePath);
  });

  ipcMain.handle('doc:open-sample', () => openSampleDocx());

  ipcMain.handle('doc:apply-edit', (_evt, op: EditOperation) => {
    if (!activeSession) throw new Error('当前没有打开的文档');
    const result = activeSession.applyEdit(op);
    return { ...result, state: getStatePayload()! };
  });

  ipcMain.handle('doc:undo', () => {
    if (!activeSession) return null;
    activeSession.undo();
    return getStatePayload();
  });

  ipcMain.handle('doc:redo', () => {
    if (!activeSession) return null;
    activeSession.redo();
    return getStatePayload();
  });

  ipcMain.handle('doc:reset-all', () => {
    if (!activeSession) return null;
    activeSession.resetAllChanges();
    return getStatePayload();
  });

  ipcMain.handle('doc:save', async () => {
    if (!activeSession) throw new Error('当前没有打开的文档');
    if (activeFilePath && !activeIsSample) {
      return saveToPath(activeFilePath);
    }
    return await handleSaveAs();
  });

  ipcMain.handle('doc:save-as', async () => handleSaveAs());

  ipcMain.handle('doc:pick-and-insert-image', async (_evt, targetId: string) => {
    if (!activeSession || !mainWindow) return null;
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

    const res = activeSession.applyEdit({
      type: 'insertImageAfter',
      targetId,
      bytes: new Uint8Array(buf),
      ext,
      widthPx: size.width || 360,
      heightPx: size.height || 240,
      alt: path.basename(imgPath),
    });
    return { ...res, state: getStatePayload()! };
  });

  ipcMain.handle('doc:export-pdf', async () => {
    if (!activeSession || !mainWindow) return null;
    const doc = activeSession.getDocument();
    const baseName = doc.fileName.replace(/\.docx$/i, '');
    const defaultPath = activeFilePath
      ? path.join(path.dirname(activeFilePath), `${baseName}.pdf`)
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
    const p = targetPath || lastSavedPath || activeFilePath;
    if (p && fs.existsSync(p)) shell.showItemInFolder(p);
  });

  ipcMain.handle('doc:open-in-onlyoffice', async (_evt, targetPath?: string) => {
    const p = targetPath || lastSavedPath || activeFilePath;
    if (!p || !fs.existsSync(p)) return false;
    const { execFile } = await import('node:child_process');
    return new Promise<boolean>((resolve) => {
      execFile('open', ['-a', '/Applications/ONLYOFFICE.app', p], (err) => {
        resolve(!err);
      });
    });
  });
}

async function handleSaveAs(): Promise<{ state: SessionStatePayload; report: SaveVerificationReport } | null> {
  if (!activeSession || !mainWindow) return null;
  const doc = activeSession.getDocument();
  const baseName = doc.fileName.replace(/\.docx$/i, '');
  const defaultPath = activeFilePath
    ? path.join(path.dirname(activeFilePath), `${baseName}-已无损修改.docx`)
    : path.join(app.getPath('desktop'), `${baseName}.docx`);

  const res = await dialog.showSaveDialog(mainWindow, {
    title: '另存为无损 Word 文档',
    defaultPath,
    filters: [{ name: 'Word 文档', extensions: ['docx'] }],
  });
  if (res.canceled || !res.filePath) return null;
  const finalPath = res.filePath.toLowerCase().endsWith('.docx') ? res.filePath : `${res.filePath}.docx`;
  return saveToPath(finalPath);
}

app.on('open-file', (event, filePath) => {
  event.preventDefault();
  if (!filePath.toLowerCase().endsWith('.docx')) return;
  if (mainWindow && !mainWindow.isDestroyed()) {
    try {
      const state = openDocxFromPath(filePath);
      mainWindow.webContents.send('doc:external-opened', state);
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

  app.on('activate', () => {
    if (BrowserWindow.getAllWindows().length === 0) createWindow();
  });
});

app.on('window-all-closed', () => {
  if (process.platform !== 'darwin') app.quit();
});

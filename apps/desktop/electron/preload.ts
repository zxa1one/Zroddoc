import { contextBridge, ipcRenderer, webUtils } from 'electron';
import type { EditOperation, SaveVerificationReport } from '@intact-office/core';
import type { ParagraphDraft } from './recovery.js';
import type { WorkspaceStatePayload } from './main.js';

export type OpenPlace = 'desktop' | 'documents' | 'downloads';

export interface RecentFileItem {
  path: string;
  name: string;
  openedAt: string;
}

export interface SaveDefaultsPayload {
  defaultDir: string;
  currentFilePath: string | null;
  suggestedBaseName: string;
  extension: 'docx' | 'docm';
  quickDirs: Array<{ label: string; path: string }>;
}

export interface IntactDesktopApi {
  getRecentFiles(): Promise<RecentFileItem[]>;
  getWorkspace(): Promise<WorkspaceStatePayload>;
  getSystemInfo(): Promise<{
    username: string;
    hasOnlyOffice: boolean;
  }>;
  importFonts(): Promise<boolean>;
  refreshFonts(): Promise<{ installedFonts: string[]; workspace: WorkspaceStatePayload | null }>;
  openDialog(place?: OpenPlace): Promise<WorkspaceStatePayload | null>;
  openPath(filePath: string): Promise<WorkspaceStatePayload>;
  newBlank(): Promise<WorkspaceStatePayload>;
  switchTab(tabId: string): Promise<WorkspaceStatePayload>;
  closeTab(tabId?: string): Promise<WorkspaceStatePayload>;
  setRecoveryDraft(tabId: string, draft: ParagraphDraft | null): void;
  applyEdit(
    op: EditOperation,
  ): Promise<{
    changed: boolean;
    count?: number;
    focusTargetId?: string;
    focusOffset?: number;
    workspace: WorkspaceStatePayload;
  }>;
  nativeEdit(cmd: 'paste' | 'copy' | 'cut' | 'undo' | 'redo' | 'selectAll'): void;
  undo(): Promise<WorkspaceStatePayload>;
  redo(): Promise<WorkspaceStatePayload>;
  resetAll(): Promise<WorkspaceStatePayload>;
  save(): Promise<{ workspace: WorkspaceStatePayload; report: SaveVerificationReport } | null>;
  saveAs(): Promise<{ workspace: WorkspaceStatePayload; report: SaveVerificationReport } | null>;
  getSaveDefaults(): Promise<SaveDefaultsPayload>;
  chooseSaveDir(currentDir?: string): Promise<string | null>;
  saveToCustomPath(
    dirPath: string,
    baseName: string,
  ): Promise<{ workspace: WorkspaceStatePayload; report: SaveVerificationReport } | null>;
  pickAndInsertImage(
    targetId: string,
  ): Promise<{ changed: boolean; workspace: WorkspaceStatePayload } | null>;
  exportPdf(): Promise<{ pdfPath: string } | null>;
  revealInFinder(targetPath?: string): Promise<void>;
  openInOnlyOffice(targetPath?: string): Promise<boolean>;
  openExternalUrl(url: string): Promise<boolean>;
  getPathForFile(file: File): string;
  onMenuCommand(cb: (cmd: string) => void): () => void;
  onExternalOpened(cb: (ws: WorkspaceStatePayload) => void): () => void;
}

const api: IntactDesktopApi = {
  getRecentFiles: () => ipcRenderer.invoke('doc:get-recent'),
  getWorkspace: () => ipcRenderer.invoke('doc:get-workspace'),
  importFonts: () => ipcRenderer.invoke('doc:import-fonts'),
  refreshFonts: () => ipcRenderer.invoke('doc:refresh-fonts'),
  getSystemInfo: () => ipcRenderer.invoke('doc:get-system-info'),
  openDialog: (place) => ipcRenderer.invoke('doc:open-dialog', place),
  openPath: (filePath) => ipcRenderer.invoke('doc:open-path', filePath),
  newBlank: () => ipcRenderer.invoke('doc:new-blank'),
  switchTab: (tabId) => ipcRenderer.invoke('doc:switch-tab', tabId),
  closeTab: (tabId) => ipcRenderer.invoke('doc:close-tab', tabId),
  setRecoveryDraft: (tabId, draft) => ipcRenderer.send('doc:recovery-draft', tabId, draft),
  applyEdit: (op) => ipcRenderer.invoke('doc:apply-edit', op),
  nativeEdit: cmd => ipcRenderer.send('editor:native', cmd),
  undo: () => ipcRenderer.invoke('doc:undo'),
  redo: () => ipcRenderer.invoke('doc:redo'),
  resetAll: () => ipcRenderer.invoke('doc:reset-all'),
  save: () => ipcRenderer.invoke('doc:save'),
  saveAs: () => ipcRenderer.invoke('doc:save-as'),
  getSaveDefaults: () => ipcRenderer.invoke('doc:get-save-defaults'),
  chooseSaveDir: (currentDir) => ipcRenderer.invoke('doc:choose-save-dir', currentDir),
  saveToCustomPath: (dirPath, baseName) => ipcRenderer.invoke('doc:save-to-custom-path', dirPath, baseName),
  pickAndInsertImage: (targetId) => ipcRenderer.invoke('doc:pick-and-insert-image', targetId),
  exportPdf: () => ipcRenderer.invoke('doc:export-pdf'),
  revealInFinder: (targetPath) => ipcRenderer.invoke('doc:reveal-in-finder', targetPath),
  openInOnlyOffice: (targetPath) => ipcRenderer.invoke('doc:open-in-onlyoffice', targetPath),
  openExternalUrl: (url) => ipcRenderer.invoke('doc:open-external-url', url),
  getPathForFile: (file) => webUtils.getPathForFile(file),
  onMenuCommand: (cb) => {
    const listener = (_evt: Electron.IpcRendererEvent, cmd: string) => cb(cmd);
    ipcRenderer.on('menu:command', listener);
    return () => ipcRenderer.removeListener('menu:command', listener);
  },
  onExternalOpened: (cb) => {
    const listener = (_evt: Electron.IpcRendererEvent, ws: WorkspaceStatePayload) => cb(ws);
    ipcRenderer.on('doc:external-opened', listener);
    return () => ipcRenderer.removeListener('doc:external-opened', listener);
  },
};

contextBridge.exposeInMainWorld('intactApi', api);

import { contextBridge, ipcRenderer, webUtils } from 'electron';
import type { EditOperation, SaveVerificationReport } from '@intact-office/core';
import type { SessionStatePayload } from './main.js';

export interface RecentFileItem {
  path: string;
  name: string;
  openedAt: string;
}

export interface IntactDesktopApi {
  getRecentFiles(): Promise<RecentFileItem[]>;
  getState(): Promise<SessionStatePayload | null>;
  getSystemInfo(): Promise<{
    username: string;
    hasOnlyOffice: boolean;
    installedFontCount: number;
    installedFonts: string[];
  }>;
  openDialog(): Promise<SessionStatePayload | null>;
  openPath(filePath: string): Promise<SessionStatePayload>;
  openSample(): Promise<SessionStatePayload>;
  applyEdit(
    op: EditOperation,
  ): Promise<{ changed: boolean; count?: number; state: SessionStatePayload }>;
  undo(): Promise<SessionStatePayload | null>;
  redo(): Promise<SessionStatePayload | null>;
  resetAll(): Promise<SessionStatePayload | null>;
  save(): Promise<{ state: SessionStatePayload; report: SaveVerificationReport } | null>;
  saveAs(): Promise<{ state: SessionStatePayload; report: SaveVerificationReport } | null>;
  pickAndInsertImage(
    targetId: string,
  ): Promise<{ changed: boolean; state: SessionStatePayload } | null>;
  exportPdf(): Promise<{ pdfPath: string } | null>;
  revealInFinder(targetPath?: string): Promise<void>;
  openInOnlyOffice(targetPath?: string): Promise<boolean>;
  getPathForFile(file: File): string;
  onMenuCommand(cb: (cmd: string) => void): () => void;
  onExternalOpened(cb: (state: SessionStatePayload) => void): () => void;
}

const api: IntactDesktopApi = {
  getRecentFiles: () => ipcRenderer.invoke('doc:get-recent'),
  getState: () => ipcRenderer.invoke('doc:get-state'),
  getSystemInfo: () => ipcRenderer.invoke('doc:get-system-info'),
  openDialog: () => ipcRenderer.invoke('doc:open-dialog'),
  openPath: (filePath) => ipcRenderer.invoke('doc:open-path', filePath),
  openSample: () => ipcRenderer.invoke('doc:open-sample'),
  applyEdit: (op) => ipcRenderer.invoke('doc:apply-edit', op),
  undo: () => ipcRenderer.invoke('doc:undo'),
  redo: () => ipcRenderer.invoke('doc:redo'),
  resetAll: () => ipcRenderer.invoke('doc:reset-all'),
  save: () => ipcRenderer.invoke('doc:save'),
  saveAs: () => ipcRenderer.invoke('doc:save-as'),
  pickAndInsertImage: (targetId) => ipcRenderer.invoke('doc:pick-and-insert-image', targetId),
  exportPdf: () => ipcRenderer.invoke('doc:export-pdf'),
  revealInFinder: (targetPath) => ipcRenderer.invoke('doc:reveal-in-finder', targetPath),
  openInOnlyOffice: (targetPath) => ipcRenderer.invoke('doc:open-in-onlyoffice', targetPath),
  getPathForFile: (file) => webUtils.getPathForFile(file),
  onMenuCommand: (cb) => {
    const listener = (_evt: Electron.IpcRendererEvent, cmd: string) => cb(cmd);
    ipcRenderer.on('menu:command', listener);
    return () => ipcRenderer.removeListener('menu:command', listener);
  },
  onExternalOpened: (cb) => {
    const listener = (_evt: Electron.IpcRendererEvent, state: SessionStatePayload) => cb(state);
    ipcRenderer.on('doc:external-opened', listener);
    return () => ipcRenderer.removeListener('doc:external-opened', listener);
  },
};

contextBridge.exposeInMainWorld('intactApi', api);

import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import type { DocxDocumentModel, EditOperation, ParagraphBlock } from '@intact-office/core';
import type { SessionStatePayload } from '../electron/main.js';
import type { RecentFileItem } from '../electron/preload.js';
import { DocumentCanvas } from './components/DocumentCanvas';
import { FindReplaceBar } from './components/FindReplaceBar';
import { FormatBar, type ActiveSelectionContext } from './components/FormatBar';
import { InspectorPanel } from './components/InspectorPanel';
import { OutlineSidebar } from './components/OutlineSidebar';
import { Toolbar } from './components/Toolbar';
import { WelcomeScreen } from './components/WelcomeScreen';

interface ToastState {
  message: string;
  isError?: boolean;
}

function findParagraphById(doc: DocxDocumentModel, id: string): ParagraphBlock | null {
  for (const b of doc.blocks) {
    if (b.type === 'paragraph' && b.id === id) return b;
    if (b.type === 'table') {
      for (const r of b.rows) {
        for (const c of r.cells) {
          const hit = c.paragraphs.find((p) => p.id === id);
          if (hit) return hit;
        }
      }
    }
  }
  for (const h of doc.headers) {
    const hit = h.paragraphs.find((p) => p.id === id);
    if (hit) return hit;
  }
  for (const f of doc.footers) {
    const hit = f.paragraphs.find((p) => p.id === id);
    if (hit) return hit;
  }
  return null;
}

export default function App() {
  const [session, setSession] = useState<SessionStatePayload | null>(null);
  const [recentFiles, setRecentFiles] = useState<RecentFileItem[]>([]);
  const [installedFonts, setInstalledFonts] = useState<string[]>([]);
  const [author, setAuthor] = useState('IntactOffice');
  const [trackChanges, setTrackChanges] = useState(false);
  const [zoom, setZoom] = useState(1);
  const [showLeft, setShowLeft] = useState(true);
  const [showRight, setShowRight] = useState(true);
  const [showFind, setShowFind] = useState(false);
  const [searchQuery, setSearchQuery] = useState('');
  const [replaceText, setReplaceText] = useState('');
  const [caseSensitive, setCaseSensitive] = useState(false);
  const [activeHighlightId, setActiveHighlightId] = useState<string | null>(null);
  const [activeSelection, setActiveSelection] = useState<ActiveSelectionContext | null>(null);
  const [isDragging, setIsDragging] = useState(false);
  const [toast, setToast] = useState<ToastState | null>(null);

  const commitDraftRef = useRef<(() => Promise<void>) | null>(null);

  const registerCommitDraft = useCallback((fn: (() => Promise<void>) | null) => {
    commitDraftRef.current = fn;
  }, []);

  const showToast = useCallback((message: string, isError = false) => {
    setToast({ message, isError });
  }, []);

  useEffect(() => {
    if (!toast) return;
    const timer = window.setTimeout(() => setToast(null), 3200);
    return () => window.clearTimeout(timer);
  }, [toast]);

  const refreshRecents = useCallback(async () => {
    try {
      const list = await window.intactApi.getRecentFiles();
      setRecentFiles(list);
    } catch {
      // Ignore
    }
  }, []);

  useEffect(() => {
    void refreshRecents();
    void window.intactApi.getSystemInfo().then((info) => {
      if (info?.username) setAuthor(info.username);
      if (info?.installedFonts) setInstalledFonts(info.installedFonts);
    });
    void window.intactApi.getState().then((st) => {
      if (st) setSession(st);
    });

    const offExternal = window.intactApi.onExternalOpened((st) => {
      setSession(st);
      setActiveSelection(null);
      void refreshRecents();
    });
    return () => {
      offExternal();
    };
  }, [refreshRecents]);

  // Keep activeSelection's paragraph snapshot synchronized with latest document state
  const syncedActiveSelection = useMemo<ActiveSelectionContext | null>(() => {
    if (!activeSelection || !session) return null;
    const fresh = findParagraphById(session.document, activeSelection.paragraph.id);
    if (!fresh) return null;
    return { ...activeSelection, paragraph: fresh };
  }, [activeSelection, session]);

  const handleOpenDialog = useCallback(async () => {
    try {
      const st = await window.intactApi.openDialog();
      if (st) {
        setSession(st);
        setActiveSelection(null);
        void refreshRecents();
      }
    } catch (err) {
      showToast(err instanceof Error ? err.message : String(err), true);
    }
  }, [refreshRecents, showToast]);

  const handleOpenPath = useCallback(
    async (filePath: string) => {
      try {
        const st = await window.intactApi.openPath(filePath);
        setSession(st);
        setActiveSelection(null);
        void refreshRecents();
      } catch (err) {
        showToast(err instanceof Error ? err.message : String(err), true);
      }
    },
    [refreshRecents, showToast],
  );

  const handleOpenSample = useCallback(async () => {
    try {
      const st = await window.intactApi.openSample();
      setSession(st);
      setActiveSelection(null);
      showToast('已加载内置示例文档：点击任意段落或表格即可使用顶部 Word 工具栏编辑');
    } catch (err) {
      showToast(err instanceof Error ? err.message : String(err), true);
    }
  }, [showToast]);

  const handleEdit = useCallback(
    async (op: EditOperation) => {
      try {
        const res = await window.intactApi.applyEdit(op);
        setSession(res.state);
        if (op.type === 'deleteParagraph' || op.type === 'deleteTableRow') {
          setActiveSelection(null);
        }
      } catch (err) {
        showToast(err instanceof Error ? err.message : String(err), true);
      }
    },
    [showToast],
  );

  const handleFormatBarOp = useCallback(
    async (op: EditOperation) => {
      if (commitDraftRef.current) {
        await commitDraftRef.current();
      }
      await handleEdit(op);
    },
    [handleEdit],
  );

  const handleInsertImage = useCallback(
    async (targetId: string) => {
      try {
        if (commitDraftRef.current) await commitDraftRef.current();
        const res = await window.intactApi.pickAndInsertImage(targetId);
        if (res) {
          setSession(res.state);
          showToast('已无损插入图片并注册到 Word 资源表');
        }
      } catch (err) {
        showToast(err instanceof Error ? err.message : String(err), true);
      }
    },
    [showToast],
  );

  const handleExportPdf = useCallback(async () => {
    try {
      if (commitDraftRef.current) await commitDraftRef.current();
      const res = await window.intactApi.exportPdf();
      if (res) {
        showToast(`已导出 PDF：${res.pdfPath.split('/').pop()}`);
      }
    } catch (err) {
      showToast(err instanceof Error ? err.message : String(err), true);
    }
  }, [showToast]);

  const handleUndo = useCallback(async () => {
    const st = await window.intactApi.undo();
    if (st) setSession(st);
  }, []);

  const handleRedo = useCallback(async () => {
    const st = await window.intactApi.redo();
    if (st) setSession(st);
  }, []);

  const handleResetAll = useCallback(async () => {
    const st = await window.intactApi.resetAll();
    if (st) {
      setSession(st);
      setActiveSelection(null);
      showToast('已还原全部未保存修改');
    }
  }, [showToast]);

  const handleSave = useCallback(async () => {
    try {
      if (commitDraftRef.current) await commitDraftRef.current();
      const res = await window.intactApi.save();
      if (res) {
        setSession(res.state);
        void refreshRecents();
        showToast(
          `无损保存成功：${res.report.untouchedEntries}/${res.report.totalEntries} 个内部组件 SHA-256 逐字节一致`,
        );
      }
    } catch (err) {
      showToast(err instanceof Error ? err.message : String(err), true);
    }
  }, [refreshRecents, showToast]);

  const handleSaveAs = useCallback(async () => {
    try {
      if (commitDraftRef.current) await commitDraftRef.current();
      const res = await window.intactApi.saveAs();
      if (res) {
        setSession(res.state);
        void refreshRecents();
        showToast(
          `已另存为无损副本：${res.report.untouchedEntries}/${res.report.totalEntries} 个原组件逐字节保留`,
        );
      }
    } catch (err) {
      showToast(err instanceof Error ? err.message : String(err), true);
    }
  }, [refreshRecents, showToast]);

  useEffect(() => {
    const offMenu = window.intactApi.onMenuCommand((cmd) => {
      switch (cmd) {
        case 'open':
          void handleOpenDialog();
          break;
        case 'open-sample':
          void handleOpenSample();
          break;
        case 'save':
          void handleSave();
          break;
        case 'save-as':
          void handleSaveAs();
          break;
        case 'export-pdf':
          void handleExportPdf();
          break;
        case 'undo':
          void handleUndo();
          break;
        case 'redo':
          void handleRedo();
          break;
        case 'find':
          setShowFind((prev) => !prev);
          break;
        case 'zoom-in':
          setZoom((z) => Math.min(1.6, Math.round((z + 0.1) * 10) / 10));
          break;
        case 'zoom-out':
          setZoom((z) => Math.max(0.7, Math.round((z - 0.1) * 10) / 10));
          break;
        case 'zoom-reset':
          setZoom(1);
          break;
        case 'toggle-left':
          setShowLeft((v) => !v);
          break;
        case 'toggle-right':
          setShowRight((v) => !v);
          break;
      }
    });
    return () => offMenu();
  }, [handleExportPdf, handleOpenDialog, handleOpenSample, handleRedo, handleSave, handleSaveAs, handleUndo]);

  const matchCount = useMemo(() => {
    if (!session || !searchQuery) return 0;
    const escaped = searchQuery.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const re = new RegExp(escaped, caseSensitive ? 'g' : 'gi');
    let total = 0;
    const scan = (txt: string) => {
      const m = txt.match(re);
      if (m) total += m.length;
    };
    for (const b of session.document.blocks) {
      if (b.type === 'paragraph') scan(b.plainText);
      else {
        for (const r of b.rows) {
          for (const c of r.cells) {
            for (const p of c.paragraphs) scan(p.plainText);
          }
        }
      }
    }
    for (const h of session.document.headers) for (const p of h.paragraphs) scan(p.plainText);
    for (const f of session.document.footers) for (const p of f.paragraphs) scan(p.plainText);
    return total;
  }, [session, searchQuery, caseSensitive]);

  const handleReplaceAll = useCallback(async () => {
    if (!searchQuery) return;
    try {
      if (commitDraftRef.current) await commitDraftRef.current();
      const res = await window.intactApi.applyEdit({
        type: 'replaceAll',
        find: searchQuery,
        replace: replaceText,
        caseSensitive,
        trackChanges,
        author,
      });
      setSession(res.state);
      showToast(
        res.count
          ? `已完成无损替换（共 ${res.count} 处${trackChanges ? '，已写入红线修订' : ''}）`
          : '未找到匹配内容',
      );
    } catch (err) {
      showToast(err instanceof Error ? err.message : String(err), true);
    }
  }, [author, caseSensitive, replaceText, searchQuery, showToast, trackChanges]);

  const handleJumpToBlock = useCallback((blockId: string) => {
    const el = document.getElementById(`block-${blockId}`);
    if (el) {
      el.scrollIntoView({ behavior: 'smooth', block: 'center' });
      setActiveHighlightId(blockId);
      window.setTimeout(() => setActiveHighlightId(null), 1500);
    }
  }, []);

  const handleDrop = useCallback(
    (e: React.DragEvent) => {
      e.preventDefault();
      setIsDragging(false);
      const file = e.dataTransfer.files?.[0];
      if (!file) return;
      const droppedPath = window.intactApi.getPathForFile(file);
      if (droppedPath) {
        void handleOpenPath(droppedPath);
      }
    },
    [handleOpenPath],
  );

  return (
    <div
      className="app-shell"
      onDragOver={(e) => {
        e.preventDefault();
        if (!isDragging) setIsDragging(true);
      }}
      onDragLeave={(e) => {
        if (e.currentTarget.contains(e.relatedTarget as Node | null)) return;
        setIsDragging(false);
      }}
      onDrop={handleDrop}
    >
      <Toolbar
        fileName={session?.document.fileName ?? null}
        isSample={Boolean(session?.isSample)}
        isDirty={Boolean(session?.isDirty)}
        canUndo={Boolean(session?.canUndo)}
        canRedo={Boolean(session?.canRedo)}
        trackChanges={trackChanges}
        zoom={zoom}
        showLeft={showLeft}
        showRight={showRight}
        showFind={showFind}
        onOpen={() => void handleOpenDialog()}
        onSave={() => void handleSave()}
        onSaveAs={() => void handleSaveAs()}
        onUndo={() => void handleUndo()}
        onRedo={() => void handleRedo()}
        onToggleTrackChanges={() => setTrackChanges((v) => !v)}
        onZoomIn={() => setZoom((z) => Math.min(1.6, Math.round((z + 0.1) * 10) / 10))}
        onZoomOut={() => setZoom((z) => Math.max(0.7, Math.round((z - 0.1) * 10) / 10))}
        onZoomReset={() => setZoom(1)}
        onToggleLeft={() => setShowLeft((v) => !v)}
        onToggleRight={() => setShowRight((v) => !v)}
        onToggleFind={() => setShowFind((v) => !v)}
      />

      {session && (
        <FormatBar
          active={syncedActiveSelection}
          installedFonts={installedFonts}
          trackChanges={trackChanges}
          author={author}
          hasTrackChangesInDoc={session.document.compatibility.hasTrackChanges}
          onToggleTrackChanges={() => setTrackChanges((v) => !v)}
          onAuthorChange={setAuthor}
          onOpenFind={() => setShowFind(true)}
          onInsertImage={handleInsertImage}
          onExportPdf={handleExportPdf}
          onFormatOp={handleFormatBarOp}
        />
      )}

      {session ? (
        <div className="workspace">
          {showLeft && (
            <OutlineSidebar
              document={session.document}
              currentFilePath={session.filePath}
              recentFiles={recentFiles}
              onJumpToBlock={handleJumpToBlock}
              onSwitchFile={(p) => void handleOpenPath(p)}
              onOpenDialog={() => void handleOpenDialog()}
            />
          )}

          <div style={{ flex: 1, minWidth: 0, display: 'flex', position: 'relative' }}>
            {showFind && (
              <FindReplaceBar
                query={searchQuery}
                replaceText={replaceText}
                caseSensitive={caseSensitive}
                matchCount={matchCount}
                trackChanges={trackChanges}
                onQueryChange={setSearchQuery}
                onReplaceTextChange={setReplaceText}
                onToggleCaseSensitive={() => setCaseSensitive((v) => !v)}
                onReplaceAll={() => void handleReplaceAll()}
                onClose={() => {
                  setShowFind(false);
                  setSearchQuery('');
                }}
              />
            )}

            <DocumentCanvas
              document={session.document}
              zoom={zoom}
              trackChanges={trackChanges}
              author={author}
              searchQuery={showFind ? searchQuery : ''}
              caseSensitive={caseSensitive}
              activeHighlightId={activeHighlightId}
              activeTargetId={syncedActiveSelection?.paragraph.id ?? null}
              onActiveChange={setActiveSelection}
              onRegisterCommitDraft={registerCommitDraft}
              onEdit={handleEdit}
            />
          </div>

          {showRight && (
            <InspectorPanel
              document={session.document}
              changes={session.changes}
              lastSaveReport={session.lastSaveReport}
              lastSavedPath={session.lastSavedPath}
              hasOnlyOffice={session.hasOnlyOffice}
              onJumpToBlock={handleJumpToBlock}
              onResetAll={() => void handleResetAll()}
              onRevealInFinder={() => void window.intactApi.revealInFinder()}
              onOpenInOnlyOffice={() => void window.intactApi.openInOnlyOffice()}
            />
          )}
        </div>
      ) : (
        <WelcomeScreen
          recentFiles={recentFiles}
          onOpenDialog={() => void handleOpenDialog()}
          onOpenSample={() => void handleOpenSample()}
          onOpenRecent={(p) => void handleOpenPath(p)}
        />
      )}

      {isDragging && (
        <div className="drop-overlay">
          <div className="drop-overlay-box">松开以无损打开 .docx 文档</div>
        </div>
      )}

      {toast && <div className={`toast ${toast.isError ? 'error' : ''}`}>{toast.message}</div>}
    </div>
  );
}

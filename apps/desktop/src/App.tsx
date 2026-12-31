import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { sectionForTarget } from '@intact-office/core';
import type {
  DocxDocumentModel,
  EditOperation,
  ParagraphBlock,
  RichPasteParagraph,
} from '@intact-office/core';
import type { WorkspaceStatePayload } from '../electron/main.js';
import type { RecentFileItem, SaveDefaultsPayload } from '../electron/preload.js';
import { DocumentCanvas } from './components/DocumentCanvas';
import { FindReplaceBar } from './components/FindReplaceBar';
import { FormatBar, type ActiveSelectionContext } from './components/FormatBar';
import { InspectorPanel } from './components/InspectorPanel';
import {
  resolveOrderedMultiSelection,
  type MultiParagraphSelection,
} from './components/multiSelection';
import { OutlineSidebar } from './components/OutlineSidebar';
import { extractFormatPainterPayload, parseHtmlToRichParagraphs, type FormatPainterPayload } from './components/richPaste';
import { extractPlainText, getSelectionOffsets } from './components/richText';
import { SaveDialogModal } from './components/SaveDialogModal';
import { StatusBar } from './components/StatusBar';
import { TabBar } from './components/TabBar';
import { Toolbar } from './components/Toolbar';
import { AppearanceDialog, useAppearance } from './components/Appearance';
import { themeColors } from './themes';
import type { OpenPlace } from '../electron/preload.js';
import { WelcomeScreen } from './components/WelcomeScreen';

interface ToastState {
  message: string;
  isError?: boolean;
}

function findParagraphContextById(
  doc: DocxDocumentModel,
  id: string,
): ActiveSelectionContext | null {
  for (const b of doc.blocks) {
    if (b.type === 'paragraph' && b.id === id) {
      return { paragraph: b, inTableCell: false, isHeaderFooter: false };
    }
    if (b.type === 'table') {
      for (const r of b.rows) {
        const canDel = b.rows.length > 1 && !r.hasVerticalMerge;
        for (let ci = 0; ci < r.cells.length; ci++) {
          const hit = r.cells[ci].paragraphs.find((p) => p.id === id);
          if (hit) {
            return {
              paragraph: hit,
              inTableCell: true,
              isHeaderFooter: false,
              tableId: b.id,
              rowIndex: r.rowIndex,
              colIndex: ci,
              canDeleteRow: canDel,
            };
          }
        }
      }
    }
  }
  for (const h of doc.headers) {
    const hit = h.paragraphs.find((p) => p.id === id);
    if (hit) return { paragraph: hit, inTableCell: false, isHeaderFooter: true };
  }
  for (const f of doc.footers) {
    const hit = f.paragraphs.find((p) => p.id === id);
    if (hit) return { paragraph: hit, inTableCell: false, isHeaderFooter: true };
  }
  return null;
}

function isFormControl(target: EventTarget | null) {
  return target instanceof HTMLElement && target.matches('input, textarea, select') && !target.hasAttribute('data-multi-input');
}

export default function App() {
  const [workspace, setWorkspace] = useState<WorkspaceStatePayload>({
    tabs: [],
    activeTabId: null,
    activeSession: null,
  });
  const [historyVersion, setHistoryVersion] = useState(0);
  const [recentFiles, setRecentFiles] = useState<RecentFileItem[] | null>(null);
  const [installedFonts, setInstalledFonts] = useState<string[]>([]);
  const [author, setAuthor] = useState('Zroddoc');
  const [trackChanges, setTrackChanges] = useState(false);
  const [printing, setPrinting] = useState(false);
  const [pageCount, setPageCount] = useState(1);
  const [headingPageHints, setHeadingPageHints] = useState<Record<string, number>>({});
  const [pageView, setPageView] = useState(true);
  const [showRuler, setShowRuler] = useState(true);
  const [showFormattingMarks, setShowFormattingMarks] = useState(false);
  const [readingMode, setReadingMode] = useState(false);
  const [zoom, setZoom] = useState(1);
  const [saveDialogDefaults, setSaveDialogDefaults] = useState<SaveDefaultsPayload | null>(null);
  const [showLeft, setShowLeft] = useState(() => localStorage.getItem('zroddoc.panel.left') !== '0');
  const [showRight, setShowRight] = useState(() => localStorage.getItem('zroddoc.panel.right') !== '0');

  useEffect(() => {
    try {
      localStorage.setItem('zroddoc.panel.left', showLeft ? '1' : '0');
    } catch {
      // Ignore storage failures
    }
  }, [showLeft]);

  useEffect(() => {
    try {
      localStorage.setItem('zroddoc.panel.right', showRight ? '1' : '0');
    } catch {
      // Ignore storage failures
    }
  }, [showRight]);
  const [showFind, setShowFind] = useState(false);
  const [searchQuery, setSearchQuery] = useState('');
  const [replaceText, setReplaceText] = useState('');
  const [caseSensitive, setCaseSensitive] = useState(false);
  const [activeHighlightId, setActiveHighlightId] = useState<string | null>(null);
  const [activeSelection, setActiveSelection] = useState<ActiveSelectionContext | null>(null);
  const [multiSelection, setMultiSelection] = useState<MultiParagraphSelection | null>(null);
  const [formatPainter, setFormatPainter] = useState<FormatPainterPayload | null>(null);
  const [pendingCursor, setPendingCursor] = useState<{ targetId: string; offset: number } | null>(null);
  const [isDragging, setIsDragging] = useState(false);
  const [toast, setToast] = useState<ToastState | null>(null);

  const commitDraftRef = useRef<(() => Promise<void>) | null>(null);
  const preReadingZoomRef = useRef<number>(1);
  const session = workspace.activeSession;
  const appearance = useAppearance();
  const { theme, settingsOpen, showSettings } = appearance;

  useEffect(() => {
    if (!session && readingMode) {
      setReadingMode(false);
    }
  }, [readingMode, session]);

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
      setRecentFiles([]);
    }
  }, []);

  const refreshFonts = useCallback(async (notify = false) => {
    try {
      const result = await window.intactApi.refreshFonts();
      setInstalledFonts(result.installedFonts);
      if (result.workspace) setWorkspace(result.workspace);
      if (notify) showToast('已重新检测本机字体');
    } catch {
      showToast('无法读取本机字体，请稍后重新检测', true);
    }
  }, [showToast]);

  const importFonts = useCallback(async () => {
    try {
      if (commitDraftRef.current) await commitDraftRef.current();
      if (await window.intactApi.importFonts()) {
        showToast('请在字体册中确认安装，返回后将自动检测');
      }
    } catch (err) {
      showToast(err instanceof Error ? err.message : String(err), true);
    }
  }, [showToast]);

  useEffect(() => {
    const scan = () => void refreshFonts();
    scan();
    window.addEventListener('focus', scan);
    return () => window.removeEventListener('focus', scan);
  }, [refreshFonts]);

  useEffect(() => {
    void refreshRecents();
    void window.intactApi.getSystemInfo().then((info) => {
      if (info?.username) setAuthor(info.username);
    });
    void window.intactApi.getWorkspace().then((ws) => {
      if (ws) setWorkspace(ws);
    });

    const offExternal = window.intactApi.onExternalOpened((ws) => {
      setWorkspace(ws);
      setActiveSelection(null);
      void refreshRecents();
    });
    return () => offExternal();
  }, [refreshRecents]);

  const syncedActiveSelection = useMemo<ActiveSelectionContext | null>(() => {
    if (!activeSelection || !session) return null;
    const fresh = findParagraphContextById(session.document, activeSelection.paragraph.id);
    if (!fresh) return null;
    return {
      ...fresh,
      selectionRange: activeSelection.selectionRange,
      caretOffset: activeSelection.caretOffset,
    };
  }, [activeSelection, session]);

  const handleSelectionChange = useCallback(
    (targetId: string, range: { start: number; end: number } | undefined, caretOffset?: number) => {
      setActiveSelection((prev) => {
        if (!prev || prev.paragraph.id !== targetId) return prev;
        const sameRange =
          prev.selectionRange?.start === range?.start && prev.selectionRange?.end === range?.end;
        if (sameRange && prev.caretOffset === caretOffset) return prev;
        return { ...prev, selectionRange: range, caretOffset };
      });
    },
    [],
  );

  const handleOpenDialog = useCallback(async (place?: OpenPlace) => {
    try {
      const ws = await window.intactApi.openDialog(place);
      if (ws) {
        setWorkspace(ws);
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
        const ws = await window.intactApi.openPath(filePath);
        setWorkspace(ws);
        setActiveSelection(null);
      } catch (err) {
        showToast(err instanceof Error ? err.message : String(err), true);
      } finally {
        void refreshRecents();
      }
    },
    [refreshRecents, showToast],
  );

  const handleNewBlank = useCallback(async () => {
    try {
      if (commitDraftRef.current) await commitDraftRef.current();
      const ws = await window.intactApi.newBlank();
      setWorkspace(ws);
      setActiveSelection(null);
    } catch (err) {
      showToast(err instanceof Error ? err.message : String(err), true);
    }
  }, [showToast]);

  const handleSwitchTab = useCallback(async (tabId: string) => {
    if (commitDraftRef.current) await commitDraftRef.current();
    const ws = await window.intactApi.switchTab(tabId);
    setWorkspace(ws);
    setActiveSelection(null);
  }, []);

  const handleCloseTab = useCallback(async (tabId?: string) => {
    if (commitDraftRef.current) await commitDraftRef.current();
    const ws = await window.intactApi.closeTab(tabId);
    if (!ws.activeSession) void refreshRecents();
    setWorkspace(ws);
    setActiveSelection(null);
  }, [refreshRecents]);

  const handleEdit = useCallback(
    async (op: EditOperation) => {
      try {
        const res = await window.intactApi.applyEdit(op);
        setWorkspace(res.workspace);

        if (op.type === 'deleteParagraph' || op.type === 'deleteTableRow' || op.type === 'deleteTableColumn') {
          setActiveSelection(null);
        } else if (res.focusTargetId && res.workspace.activeSession) {
          const nextCtx = findParagraphContextById(
            res.workspace.activeSession.document,
            res.focusTargetId,
          );
          if (nextCtx) {
            setActiveSelection(nextCtx);
            setPendingCursor({ targetId: res.focusTargetId, offset: res.focusOffset ?? 0 });
          }
        }
        return { focusTargetId: res.focusTargetId, focusOffset: res.focusOffset };
      } catch (err) {
        showToast(err instanceof Error ? err.message : String(err), true);
      }
    },
    [showToast],
  );

  const handleFormatBarOp = useCallback(
    async (op: EditOperation) => {
      if (commitDraftRef.current) await commitDraftRef.current();
      return Boolean(await handleEdit(op));
    },
    [handleEdit],
  );

  const handleTriggerFormatPainter = useCallback(
    (mode: 'single' | 'locked') => {
      if (!syncedActiveSelection) return;
      const payload = extractFormatPainterPayload(
        syncedActiveSelection.paragraph,
        mode,
        syncedActiveSelection.selectionRange,
        syncedActiveSelection.caretOffset,
      );
      setFormatPainter(payload);
      showToast(
        mode === 'locked'
          ? '格式刷已锁定：可连续点击多个段落应用（按 Esc 退出）'
          : '已复制当前样式：点击目标段落或划词应用格式',
      );
    },
    [showToast, syncedActiveSelection],
  );

  const handleApplyFormatPainter = useCallback(
    async (targetId: string, range?: { start: number; end: number }) => {
      if (!formatPainter) return;
      if (commitDraftRef.current) await commitDraftRef.current();
      await handleEdit({
        type: 'applyPaintedFormat',
        targetId,
        range,
        charFormat: formatPainter.charFormat,
        paragraphLayout: range ? undefined : formatPainter.paragraphLayout,
      });
      if (formatPainter.mode === 'single') {
        setFormatPainter(null);
      }
      showToast(range ? '已将格式刷应用到选中文字' : '已将格式刷应用到目标段落');
    },
    [formatPainter, handleEdit, showToast],
  );

  const activeSectionIndex = useMemo(() => session
    ? sectionForTarget(session.document, syncedActiveSelection?.paragraph.id)?.sectionIndex ?? 0 : 0,
    [session, syncedActiveSelection?.paragraph.id]);

  const activeSectionPageSetup =
    session?.document.sections[activeSectionIndex]?.pageSetup ?? session?.document.pageSetup;

  const resolvedMultiSelection = useMemo(
    () => (session ? resolveOrderedMultiSelection(session.document.blocks, multiSelection) : null),
    [multiSelection, session],
  );

  useEffect(() => {
    setMultiSelection(null);
  }, [workspace.activeTabId]);

  const handleToggleReadingMode = useCallback(async () => {
    if (!session) return;
    if (!readingMode) {
      if (commitDraftRef.current) await commitDraftRef.current();
      setActiveSelection(null);
      setMultiSelection(null);
      setFormatPainter(null);
      setShowFind(false);
      preReadingZoomRef.current = zoom;
      setReadingMode(true);
    } else {
      setReadingMode(false);
      setZoom(preReadingZoomRef.current);
    }
  }, [readingMode, session, zoom]);

  const handleFitReadingWidth = useCallback(() => {
    if (!session) return;
    const viewport = document.querySelector('.paper-wrapper')?.parentElement?.getBoundingClientRect();
    const sheets = [...document.querySelectorAll<HTMLElement>('[data-section-index]')];
    const visible = sheets.find(sheet => {
      const rect = sheet.getBoundingClientRect();
      return rect.bottom > (viewport?.top ?? 0) + 20 && rect.top < (viewport?.bottom ?? window.innerHeight);
    });
    const setup = session.document.sections[Number(visible?.dataset.sectionIndex)]?.pageSetup ?? activeSectionPageSetup;
    const pageWidthPx = Math.max(200, Math.round((setup ?? session.document.pageSetup).widthPt * (96 / 72)));
    const avail = Math.max(320, window.innerWidth - 96);
    const next = Math.max(0.5, Math.min(2.5, Math.floor((avail / pageWidthPx) * 20) / 20));
    setZoom(next);
  }, [session, activeSectionPageSetup]);

  const copyMultiSelectionToClipboard = useCallback(async (): Promise<boolean> => {
    if (!resolvedMultiSelection) return false;
    try {
      if (typeof ClipboardItem !== 'undefined' && navigator.clipboard?.write) {
        const item = new ClipboardItem({
          'text/plain': new Blob([resolvedMultiSelection.plainText], { type: 'text/plain' }),
          'text/html': new Blob([resolvedMultiSelection.html], { type: 'text/html' }),
        });
        await navigator.clipboard.write([item]);
      } else {
        await navigator.clipboard.writeText(resolvedMultiSelection.plainText);
      }
      return true;
    } catch {
      try {
        await navigator.clipboard.writeText(resolvedMultiSelection.plainText);
        return true;
      } catch {
        return false;
      }
    }
  }, [resolvedMultiSelection]);

  const multiInput = useRef<HTMLTextAreaElement>(null);
  const composing = useRef(false);
  const replacing = useRef(false);
  const replaceSelected = useCallback(async (text?: string, paragraphs?: RichPasteParagraph[]) => {
    if (!resolvedMultiSelection || replacing.current) return;
    const { startId, startOffset, endId, endOffset } = resolvedMultiSelection;
    replacing.current = true;
    try {
      const res = await handleEdit({ type: 'deleteMultiParagraphRange', startId, startOffset, endId, endOffset,
        replacementText: text, replacementParagraphs: paragraphs });
      if (res) setMultiSelection(null);
    } finally {
      replacing.current = false;
    }
  }, [resolvedMultiSelection, handleEdit]);

  const selectAll = useCallback(() => {
    if (isFormControl(document.activeElement) || !session || saveDialogDefaults || settingsOpen || readingMode) {
      window.intactApi.nativeEdit('selectAll');
      return;
    }
    if (composing.current) return;
    const current = syncedActiveSelection;
    const editor = document.querySelector<HTMLElement>('.paper-stack .rich-editor');
    // Native selection and uncommitted input can be newer than the last React render.
    const range = editor ? getSelectionOffsets(editor) : current?.selectionRange;
    const length = editor ? extractPlainText(editor).length : current?.paragraph.plainText.length;
    if (editor && length && (!range || range.start !== 0 || range.end < length)) {
      editor.focus({ preventScroll: true });
      window.intactApi.nativeEdit('selectAll');
      return;
    }
    const body = session.document.blocks.filter((b): b is ParagraphBlock => b.type === 'paragraph');
    if (body.length < 2) {
      if (editor) window.intactApi.nativeEdit('selectAll');
      else if (body.length) {
        setActiveSelection(findParagraphContextById(session.document, body[0].id));
        requestAnimationFrame(() => {
          if (document.activeElement?.matches('.rich-editor')) window.intactApi.nativeEdit('selectAll');
        });
      }
      return;
    }
    const last = body[body.length - 1];
    const lastLength = current?.paragraph.id === last.id ? length ?? last.plainText.length : last.plainText.length;
    void commitDraftRef.current?.();
    setActiveSelection(null);
    setMultiSelection({ anchorId: body[0].id, anchorOffset: 0, focusId: last.id, focusOffset: lastLength });
    showToast(`已全选正文全部 ${body.length} 个段落`);
  }, [session, syncedActiveSelection, saveDialogDefaults, settingsOpen, readingMode, showToast]);

  React.useLayoutEffect(() => {
    const input = multiInput.current;
    if (!input || composing.current) return;
    input.value = resolvedMultiSelection?.plainText ?? '';
    if (isFormControl(document.activeElement)) return;
    input.focus({ preventScroll: true });
    input.select();
  }, [multiSelection, resolvedMultiSelection?.plainText, settingsOpen, saveDialogDefaults, readingMode]);

  useEffect(() => {
    const onGlobalKeyDown = (e: KeyboardEvent) => {
      if (document.querySelector('dialog.appearance[open]')) return;
      if (e.isComposing || composing.current || e.keyCode === 229 || e.key === 'Process') return;
      const inFormInput = isFormControl(e.target);

      if (e.key === 'Escape') {
        if (saveDialogDefaults) return;
        if (multiSelection) {
          e.preventDefault();
          setMultiSelection(null);
          return;
        }
        if (readingMode) {
          e.preventDefault();
          void handleToggleReadingMode();
          return;
        }
        if (formatPainter) {
          setFormatPainter(null);
          return;
        }
      }
      if ((e.metaKey || e.ctrlKey) && e.shiftKey && e.key.toLowerCase() === 'f' && session) {
        e.preventDefault();
        void handleToggleReadingMode();
        return;
      }

      if ((e.metaKey || e.ctrlKey) && !e.shiftKey && e.key.toLowerCase() === 'a' && !inFormInput) {
        e.preventDefault();
        selectAll();
        return;
      }

      // Keyboard commands while a cross-paragraph selection is active
      if (resolvedMultiSelection && !readingMode && !inFormInput && !saveDialogDefaults) {
        const mod = e.metaKey || e.ctrlKey;
        const lower = e.key.toLowerCase();
        if (mod && !e.shiftKey && lower === 'c') {
          e.preventDefault();
          void copyMultiSelectionToClipboard().then(ok =>
            showToast(ok ? `已复制跨段选中内容（共 ${resolvedMultiSelection.paragraphs.length} 段）` : '无法写入剪贴板', !ok));
          return;
        }
        if (mod && !e.shiftKey && lower === 'x') {
          e.preventDefault();
          void copyMultiSelectionToClipboard().then(ok => {
            if (ok) void replaceSelected();
            else showToast('无法写入剪贴板，已保留选中内容', true);
          });
          return;
        }
        if (e.key === 'Backspace' || e.key === 'Delete') {
          e.preventDefault();
          void replaceSelected();
          return;
        }
        if (mod && !e.shiftKey && ['b', 'i', 'u'].includes(lower)) {
          e.preventDefault();
          const key = lower === 'b' ? 'bold' : lower === 'i' ? 'italic' : 'underline';
          void handleFormatBarOp({
            type: 'formatMultiParagraphs',
            targetIds: resolvedMultiSelection.targetIds,
            ranges: resolvedMultiSelection.ranges,
            format: { [key]: !resolvedMultiSelection.format[key] },
          });
          return;
        }
        // Let the IME commit real text through the selection input. A keydown
        // may only be the first keystroke of a composition that gets cancelled.
        if (!mod && e.key.length === 1 && e.target !== multiInput.current) {
          multiInput.current?.focus({ preventScroll: true });
        }
      }

      if ((e.metaKey || e.ctrlKey) && e.shiftKey && e.key.toLowerCase() === 'c' && syncedActiveSelection) {
        e.preventDefault();
        handleTriggerFormatPainter('single');
        return;
      }
      if ((e.metaKey || e.ctrlKey) && e.shiftKey && e.key.toLowerCase() === 'v' && formatPainter && syncedActiveSelection) {
        e.preventDefault();
        void handleApplyFormatPainter(
          syncedActiveSelection.paragraph.id,
          syncedActiveSelection.selectionRange,
        );
      }
    };
    const onGlobalPaste = (e: ClipboardEvent) => {
      if (!resolvedMultiSelection || readingMode || saveDialogDefaults) return;
      if (isFormControl(e.target) || !e.clipboardData || composing.current) return;
      const html = e.clipboardData.getData('text/html');
      const plain = e.clipboardData.getData('text/plain');
      const rich = html ? parseHtmlToRichParagraphs(html) : [];
      e.preventDefault();
      e.stopPropagation();
      if (rich.length) void replaceSelected(undefined, rich);
      else if (plain) {
        const paragraphs = plain.replace(/\r\n?/g, '\n').split('\n').map(text => ({ runs: [{ text }] }));
        void replaceSelected(undefined, paragraphs);
      }
    };
    const copyOrCut = (e: ClipboardEvent) => {
      if (!resolvedMultiSelection || isFormControl(e.target) || !e.clipboardData || composing.current) return;
      e.preventDefault();
      e.clipboardData.setData('text/plain', resolvedMultiSelection.plainText);
      e.clipboardData.setData('text/html', resolvedMultiSelection.html);
      if (e.type === 'cut' && !readingMode) void replaceSelected();
    };
    window.addEventListener('copy', copyOrCut, true);
    window.addEventListener('cut', copyOrCut, true);
    window.addEventListener('keydown', onGlobalKeyDown);
    window.addEventListener('paste', onGlobalPaste, true);
    return () => {
      window.removeEventListener('keydown', onGlobalKeyDown);
      window.removeEventListener('paste', onGlobalPaste, true);
      window.removeEventListener('copy', copyOrCut, true);
      window.removeEventListener('cut', copyOrCut, true);
    };
  }, [
    copyMultiSelectionToClipboard,
    replaceSelected,
    selectAll,
    formatPainter,
    handleApplyFormatPainter,
    handleEdit,
    handleFormatBarOp,
    handleToggleReadingMode,
    handleTriggerFormatPainter,
    multiSelection,
    readingMode,
    resolvedMultiSelection,
    saveDialogDefaults,
    session,
    showToast,
    syncedActiveSelection,
  ]);

  const handleInsertImage = useCallback(
    async (targetId: string) => {
      try {
        if (commitDraftRef.current) await commitDraftRef.current();
        const res = await window.intactApi.pickAndInsertImage(targetId);
        if (res) {
          setWorkspace(res.workspace);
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
      setActiveSelection(null);
      setPrinting(true);
      if (document.fonts?.ready) await document.fonts.ready;
      await new Promise<void>(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve())));
      const res = await window.intactApi.exportPdf();
      if (res) {
        showToast(`已导出 PDF：${res.pdfPath.split('/').pop()}`);
      }
    } catch (err) {
      showToast(err instanceof Error ? err.message : String(err), true);
    } finally {
      setPrinting(false);
    }
  }, [showToast]);

  const handleUndo = useCallback(async () => {
    const ws = await window.intactApi.undo();
    setWorkspace(ws);
    setHistoryVersion(v => v + 1);
  }, []);

  const handleRedo = useCallback(async () => {
    const ws = await window.intactApi.redo();
    setWorkspace(ws);
    setHistoryVersion(v => v + 1);
  }, []);

  const handleResetAll = useCallback(async () => {
    commitDraftRef.current = null;
    setPendingCursor(null);
    setMultiSelection(null);
    setActiveSelection(null);
    const ws = await window.intactApi.resetAll();
    setWorkspace(ws);
    setHistoryVersion(v => v + 1);
    showToast('已还原全部未保存修改');
  }, [showToast]);

  const togglePageView = useCallback(async () => {
    if (commitDraftRef.current) await commitDraftRef.current();
    setActiveSelection(null);
    setPageView(v => !v);
  }, []);

  const handleOpenSaveDialog = useCallback(
    async (suggestCopyName = false) => {
      try {
        if (commitDraftRef.current) await commitDraftRef.current();
        const defaults = await window.intactApi.getSaveDefaults();
        const suggestedBaseName =
          suggestCopyName && !defaults.suggestedBaseName.endsWith('-副本')
            ? `${defaults.suggestedBaseName}-副本`
            : defaults.suggestedBaseName;
        setSaveDialogDefaults({ ...defaults, suggestedBaseName });
      } catch (err) {
        showToast(err instanceof Error ? err.message : String(err), true);
      }
    },
    [showToast],
  );

  const handleConfirmCustomSave = useCallback(
    async (dirPath: string, baseName: string): Promise<boolean> => {
      if (commitDraftRef.current) await commitDraftRef.current();
      const res = await window.intactApi.saveToCustomPath(dirPath, baseName);
      if (!res) return false;
      setWorkspace(res.workspace);
      void refreshRecents();
      const savedName = res.workspace.activeSession?.document.fileName ?? baseName;
      showToast(
        `已保存「${savedName}」：${res.report.untouchedEntries}/${res.report.totalEntries} 个原组件 SHA-256 逐字节一致`,
      );
      return true;
    },
    [refreshRecents, showToast],
  );

  const handleQuickSave = useCallback(async () => {
    try {
      if (commitDraftRef.current) await commitDraftRef.current();
      if (!session?.filePath) {
        await handleOpenSaveDialog(false);
        return;
      }
      const res = await window.intactApi.save();
      if (res) {
        setWorkspace(res.workspace);
        void refreshRecents();
        showToast(
          `无损保存成功：${res.report.untouchedEntries}/${res.report.totalEntries} 个原组件 SHA-256 逐字节一致`,
        );
      }
    } catch (err) {
      showToast(err instanceof Error ? err.message : String(err), true);
    }
  }, [handleOpenSaveDialog, refreshRecents, session?.filePath, showToast]);

  const handleSaveAs = useCallback(async () => {
    await handleOpenSaveDialog(true);
  }, [handleOpenSaveDialog]);

  useEffect(() => {
    const offMenu = window.intactApi.onMenuCommand((cmd) => {
      if (cmd === 'selectAll') return selectAll();
      if (cmd === 'undo' || cmd === 'redo') {
        if (isFormControl(document.activeElement)) return window.intactApi.nativeEdit(cmd);
        if (settingsOpen || saveDialogDefaults || composing.current) return;
      }
      if (settingsOpen) return;
      if (cmd === 'settings') {
        if (!saveDialogDefaults && !printing) showSettings(true);
        return;
      }
      switch (cmd) {
        case 'new-blank':
          void handleNewBlank();
          break;
        case 'open':
          void handleOpenDialog();
          break;
        case 'save':
          void handleQuickSave();
          break;
        case 'save-as':
          void handleSaveAs();
          break;
        case 'export-pdf':
          void handleExportPdf();
          break;
        case 'close-tab':
          void handleCloseTab();
          break;
        case 'undo':
          void handleUndo();
          break;
        case 'redo':
          void handleRedo();
          break;
        case 'find':
          if (!session) document.getElementById('recent-search')?.focus();
          else setShowFind((prev) => !prev);
          break;
        case 'toggle-page-view':
          void togglePageView();
          break;
        case 'toggle-reading-mode':
          void handleToggleReadingMode();
          break;
        case 'toggle-ruler':
          setShowRuler((v) => !v);
          break;
        case 'zoom-in':
          setZoom((z) => Math.min(2.5, Math.round((z + 0.1) * 10) / 10));
          break;
        case 'zoom-out':
          setZoom((z) => Math.max(0.5, Math.round((z - 0.1) * 10) / 10));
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
  }, [
    settingsOpen, showSettings, saveDialogDefaults, printing, selectAll,
    handleCloseTab,
    handleExportPdf,
    handleNewBlank,
    session,
    handleOpenDialog,
    handleQuickSave,
    handleRedo,
    handleSaveAs,
    handleToggleReadingMode,
    togglePageView,
    handleUndo,
  ]);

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
      setWorkspace(res.workspace);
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

  const handleJumpToBookmark = useCallback(
    (bookmarkName: string) => {
      if (!session) return;
      const targetP = session.document.blocks.find(
        (b): b is ParagraphBlock =>
          b.type === 'paragraph' && Boolean(b.bookmarks?.includes(bookmarkName)),
      );
      if (targetP) handleJumpToBlock(targetP.id);
    },
    [handleJumpToBlock, session],
  );

  const handleDrop = useCallback(
    (e: React.DragEvent) => {
      e.preventDefault();
      setIsDragging(false);
      const files = Array.from(e.dataTransfer.files ?? []);
      for (const file of files) {
        const droppedPath = window.intactApi.getPathForFile(file);
        if (droppedPath) void handleOpenPath(droppedPath);
      }
    },
    [handleOpenPath],
  );

  const handleAddComment = useCallback(
    async (targetId: string, text: string) => {
      const ok = await handleFormatBarOp({ type: 'addComment', targetId, text, author });
      if (ok) showToast('已写入微软 Word 原生批注');
      return ok;
    },
    [author, handleFormatBarOp, showToast],
  );

  const handleDeleteComment = useCallback(
    async (commentId: string) => {
      const ok = await handleFormatBarOp({ type: 'deleteComment', commentId });
      if (ok) showToast('已删除批注');
    },
    [handleFormatBarOp, showToast],
  );

  const handleReplyComment = useCallback(
    async (parentCommentId: string, text: string) => {
      const ok = await handleFormatBarOp({ type: 'replyToComment', parentCommentId, text, author });
      if (ok) showToast('已写入 Word 楼中楼批注回复');
      return ok;
    },
    [author, handleFormatBarOp, showToast],
  );

  const handleToggleCommentResolved = useCallback(
    async (commentId: string, resolved: boolean) => {
      const ok = await handleFormatBarOp({ type: 'setCommentResolved', commentId, resolved });
      if (ok) showToast(resolved ? '已将批注标记为已解决' : '已重新打开批注');
    },
    [handleFormatBarOp, showToast],
  );

  const handleResolveRevision = useCallback(
    async (revisionId: string, partPath: string, action: 'accept' | 'reject') => {
      const ok = await handleFormatBarOp({ type: 'resolveSingleTrackChange', revisionId, partPath, action });
      if (ok) showToast(action === 'accept' ? '已接受该条修订' : '已拒绝该条修订');
    },
    [handleFormatBarOp, showToast],
  );

  const handleResolveAllRevisions = useCallback(
    async (action: 'accept' | 'reject') => {
      const ok = await handleFormatBarOp({
        type: action === 'accept' ? 'acceptAllTrackChanges' : 'rejectAllTrackChanges',
      });
      if (ok) showToast(action === 'accept' ? '已接受全部修订' : '已拒绝全部修订');
    },
    [handleFormatBarOp, showToast],
  );

  return (
    <div
      data-theme={theme.id}
      data-dark={theme.dark}
      style={themeColors(theme)}
      className={`app-shell ${readingMode ? 'reading-mode' : ''}`}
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
      {resolvedMultiSelection && !settingsOpen && !saveDialogDefaults && !readingMode && (
        <textarea
          ref={multiInput}
          data-multi-input=""
          className="multi-selection-input"
          aria-label="替换选中段落"
          tabIndex={-1}
          defaultValue={resolvedMultiSelection.plainText}
          onCompositionStart={() => { composing.current = true; }}
          onCompositionEnd={e => {
            composing.current = false;
            // The final input event may follow compositionend on macOS.
            if (e.data) void replaceSelected(e.data);
            else {
              e.currentTarget.value = resolvedMultiSelection.plainText;
              e.currentTarget.select();
            }
          }}
          onBlur={() => { composing.current = false; }}
          onInput={e => {
            if (composing.current || (e.nativeEvent as InputEvent).isComposing) return;
            const text = (e.nativeEvent as InputEvent).data ?? e.currentTarget.value;
            if (text && ((e.nativeEvent as InputEvent).data != null || text !== resolvedMultiSelection.plainText)) {
              void replaceSelected(text);
            }
          }}
        />
      )}
      {settingsOpen && <AppearanceDialog controls={appearance} />}
      {session && !readingMode && (
        <Toolbar
          onSettings={() => showSettings(true)}
          fileName={session?.document.fileName ?? null}
          isDirty={Boolean(session?.isDirty)}
          canUndo={Boolean(session?.canUndo)}
          canRedo={Boolean(session?.canRedo)}
          trackChanges={trackChanges}
          pageView={pageView}
          zoom={zoom}
          showLeft={showLeft}
          showRight={showRight}
          showFind={showFind}
          onOpen={() => void handleOpenDialog()}
          onSave={() => void handleOpenSaveDialog(false)}
          onSaveAs={() => void handleSaveAs()}
          onUndo={() => void handleUndo()}
          onRedo={() => void handleRedo()}
          onToggleTrackChanges={() => setTrackChanges((v) => !v)}
          onTogglePageView={() => void togglePageView()}
          onZoomIn={() => setZoom((z) => Math.min(2.5, Math.round((z + 0.1) * 10) / 10))}
          onZoomOut={() => setZoom((z) => Math.max(0.5, Math.round((z - 0.1) * 10) / 10))}
          onZoomReset={() => setZoom(1)}
          onToggleLeft={() => setShowLeft((v) => !v)}
          onToggleRight={() => setShowRight((v) => !v)}
          onToggleFind={() => setShowFind((v) => !v)}
        />
      )}

      {!readingMode && (
        <TabBar
          tabs={workspace.tabs}
          activeTabId={workspace.activeTabId}
          onSwitchTab={(id) => void handleSwitchTab(id)}
          onCloseTab={(id) => void handleCloseTab(id)}
          onNewBlank={() => void handleNewBlank()}
        />
      )}

      {session && !readingMode && (
        <FormatBar
          active={syncedActiveSelection}
          multiSelection={resolvedMultiSelection}
          pageSetup={activeSectionPageSetup ?? session.document.pageSetup}
          sections={session.document.sections}
          activeSectionIndex={activeSectionIndex}
          hasToc={session.document.hasToc}
          references={session.document.references}
          headingPageHints={headingPageHints}
          showRuler={showRuler}
          showFormattingMarks={showFormattingMarks}
          onToggleFormattingMarks={() => setShowFormattingMarks((v) => !v)}
          formatPainter={formatPainter}
          installedFonts={installedFonts}
          trackChanges={trackChanges}
          author={author}
          hasTrackChangesInDoc={session.document.compatibility.hasTrackChanges}
          onToggleTrackChanges={() => setTrackChanges((v) => !v)}
          onToggleRuler={() => setShowRuler((v) => !v)}
          onTriggerFormatPainter={handleTriggerFormatPainter}
          onCancelFormatPainter={() => setFormatPainter(null)}
          onAuthorChange={setAuthor}
          onOpenFind={() => setShowFind(true)}
          onInsertImage={handleInsertImage}
          onExportPdf={handleExportPdf}
          onFormatOp={handleFormatBarOp}
        />
      )}

      {session ? (
        <div className="workspace">
          {showLeft && !readingMode && (
            <OutlineSidebar
              pageCount={pageView ? pageCount : undefined}
              document={session.document}
              currentFilePath={session.filePath}
              recentFiles={recentFiles ?? []}
              onJumpToBlock={handleJumpToBlock}
              onSwitchFile={(p) => void handleOpenPath(p)}
              onOpenDialog={() => void handleOpenDialog()}
              onClose={() => setShowLeft(false)}
            />
          )}

          <div style={{ flex: 1, minWidth: 0, display: 'flex', position: 'relative' }}>
            {showFind && !readingMode && (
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
              onPageCount={setPageCount}
              onHeadingPageHints={setHeadingPageHints}
              onJumpToBookmark={handleJumpToBookmark}
              key={session.tabId}
              historyVersion={historyVersion}
              document={session.document}
              zoom={zoom}
              pageView={pageView || printing}
              showRuler={showRuler && !printing && !readingMode}
              showFormattingMarks={showFormattingMarks && !printing && !readingMode}
              readOnly={readingMode || printing}
              multiSelection={readingMode || printing ? null : multiSelection}
              onMultiSelectionChange={setMultiSelection}
              formatPainterActive={Boolean(formatPainter) && !readingMode}
              onApplyFormatPainter={handleApplyFormatPainter}
              trackChanges={trackChanges}
              author={author}
              searchQuery={showFind && !readingMode && !printing ? searchQuery : ''}
              caseSensitive={caseSensitive}
              activeHighlightId={readingMode || printing ? null : activeHighlightId}
              activeSelection={readingMode ? null : syncedActiveSelection}
              activeTargetId={readingMode ? null : syncedActiveSelection?.paragraph.id ?? null}
              pendingCursor={readingMode ? null : pendingCursor}
              onConsumePendingCursor={() => setPendingCursor(null)}
              onActiveChange={setActiveSelection}
              onSelectionChange={handleSelectionChange}
              onRecoveryDraft={(draft) => window.intactApi.setRecoveryDraft?.(session.tabId, draft)}
              onRegisterCommitDraft={registerCommitDraft}
              onZoomWheel={setZoom}
              onOpenExternalUrl={(url) => void window.intactApi.openExternalUrl(url)}
              onEdit={handleEdit}
            />
          </div>

          {showRight && !readingMode && (
            <InspectorPanel
              onImportFonts={() => void importFonts()}
              onRefreshFonts={() => void refreshFonts(true)}
              fontsReady={installedFonts.length > 0}
              document={session.document}
              changes={session.changes}
              activeParagraphId={syncedActiveSelection?.paragraph.id ?? null}
              author={author}
              lastSaveReport={session.lastSaveReport}
              lastSavedPath={session.lastSavedPath}
              hasOnlyOffice={session.hasOnlyOffice}
              onJumpToBlock={handleJumpToBlock}
              onAddComment={handleAddComment}
              onReplyComment={handleReplyComment}
              onToggleCommentResolved={handleToggleCommentResolved}
              onDeleteComment={handleDeleteComment}
              onResolveRevision={handleResolveRevision}
              onResolveAllRevisions={handleResolveAllRevisions}
              onResetAll={() => void handleResetAll()}
              onRevealInFinder={() => void window.intactApi.revealInFinder()}
              onOpenInOnlyOffice={() => void window.intactApi.openInOnlyOffice()}
              onClose={() => setShowRight(false)}
            />
          )}
        </div>
      ) : (
        recentFiles && <WelcomeScreen
          controls={appearance}
          recentFiles={recentFiles}
          onOpenDialog={place => void handleOpenDialog(place)}
          onNewBlank={() => void handleNewBlank()}
          onOpenRecent={(p) => void handleOpenPath(p)}
        />
      )}

      {session && !printing && (
        <StatusBar
          readingMode={readingMode}
          pageView={pageView}
          pageCount={pageCount}
          wordCount={session.document.stats.words}
          filePath={session.filePath}
          zoom={zoom}
          onZoomChange={setZoom}
          onZoomReset={() => setZoom(1)}
          onFitWidth={handleFitReadingWidth}
          onToggleReadingMode={() => void handleToggleReadingMode()}
        />
      )}

      {saveDialogDefaults && (
        <SaveDialogModal
          defaults={saveDialogDefaults}
          onChooseDir={(cur) => window.intactApi.chooseSaveDir(cur)}
          onConfirm={handleConfirmCustomSave}
          onClose={() => setSaveDialogDefaults(null)}
        />
      )}

      {isDragging && (
        <div className="drop-overlay">
          <div className="drop-overlay-box">松开以打开 Word 文档（支持多文件拖入）</div>
        </div>
      )}

      {toast && <div className={`toast ${toast.isError ? 'error' : ''}`}>{toast.message}</div>}
    </div>
  );
}

import { useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState } from 'react';
import {
  AlertCircle,
  CheckCircle2,
  ExternalLink,
  FolderOpen,
  Moon,
  PanelLeft,
  Search,
  Sun,
  X,
} from 'lucide-react';
import { Sidebar } from './components/Sidebar';
import { DropZoneStage } from './components/DropZoneStage';
import { DiffTable, type DiffTableHandle } from './components/DiffTable';
import { InclusionButtons } from './components/Inclusion';
import { SheetTabBar } from './components/SheetTabBar';
import { ExportModal } from './components/ExportModal';
import { SvnHoverTooltip, type SvnHoverState } from './components/SvnHoverTooltip';
import { UpdateButton, UpdateProgressDialog } from './components/UpdateButton';
import {
  createReviewIndex,
  makeCellCommentTargetId,
  makeHeaderCommentTargetId,
  matchesSearch,
} from './lib/review';
import { Dialog, DialogContent } from './components/ui/dialog';
import { Badge } from './components/ui/badge';
import { Button } from './components/ui/button';
import {
  buildMergedWorkbookBytesMulti,
  dict,
  hasColumnContext,
  computeWorkbookDiff,
  createInitialDecisions,
  createInitialWorkbookDecisions,
  exportMergedWorkbookMulti,
  makeCellKey,
  parseExcelBuffer,
  parseExcelFile,
} from './lib/excelEngine';
import {
  base64ToArrayBuffer,
  canCheckForUpdate,
  isDesktopApp,
  nativeCheckForUpdate,
  nativeGetUpdateStatus,
  nativeOpenPath,
  nativeOpenUrl,
  nativePickExcelFile,
  nativeRevealInExplorer,
  nativeSaveExcelFile,
  nativeSetWindowTheme,
  nativeStartUpdate,
  nativeSvnCatRevision,
  nativeSvnGetFileHistory,
  nativeSvnPrefetchRevisions,
  type AppUpdateInfo,
  type AppUpdateStatus,
} from './lib/desktopBridge';
import {
  createSvnBlameResolver,
  getGallopProbeRevisions,
  SVN_HISTORY_LIMIT,
  type SvnBlameResolver,
} from './lib/svnBlame';
import { cn } from './lib/utils';
import type {
  CellChoice,
  DiffResult,
  MergeDecisions,
  ParsedWorkbook,
  SheetDecision,
  SidebarFilter,
  WorkbookDecisions,
} from './types';

function TableToggle({
  pressed,
  onClick,
  children,
}: {
  pressed: boolean;
  onClick: () => void;
  children: string;
}) {
  return (
    <Button
      size="sm"
      className="w-24 px-0"
      variant={pressed ? 'default' : 'outline'}
      aria-pressed={pressed}
      onClick={onClick}
    >
      {children}
    </Button>
  );
}

function makeDefaultExportName(wbA: ParsedWorkbook | null): string {
  const base = wbA ? wbA.fileName.replace(/\.(xlsx|xls|csv)$/i, '') : '合并表格';
  const now = new Date();
  const stamp = `${now.getFullYear()}${String(now.getMonth() + 1).padStart(2, '0')}${String(
    now.getDate()
  ).padStart(2, '0')}`;
  return `${base}_合并_${stamp}.xlsx`;
}

function getCommentKeys(diff: DiffResult): string[] {
  const keys: string[] = [];
  for (const col of diff.columns) {
    if (col.headerCommentDiff.commentA || col.headerCommentDiff.commentB)
      keys.push(makeHeaderCommentTargetId(col.key));
  }
  for (const row of diff.rows) {
    for (const colKey of row.commentDiffColKeys)
      keys.push(makeCellCommentTargetId(row.id, colKey));
  }
  return keys;
}

interface ToastState {
  type: 'success' | 'error';
  message: string;
  savedPath?: string;
}

function withEntry<T>(source: Record<string, T>, key: string, value: T) {
  if (source[key] === value) return source;
  const next = dict(source);
  next[key] = value;
  return next;
}

const EMPTY_SHEET_DECISIONS: MergeDecisions = {
  cellChoices: dict(),
  cellCommentChoices: dict(),
  rowIncludes: dict(),
  columnIncludes: dict(),
  headerNameChoices: dict(),
  headerCommentChoices: dict(),
};

const MIN_TABLE_ZOOM = 0.5;
const MAX_TABLE_ZOOM = 2.0;
const TABLE_ZOOM_STEP = 0.1;

function clampTableZoom(value: number): number {
  const clamped = Math.min(MAX_TABLE_ZOOM, Math.max(MIN_TABLE_ZOOM, value));
  return Math.round(clamped * 100) / 100;
}

export default function App() {
  const [theme, setTheme] = useState<'dark' | 'light'>('dark');
  const [sidebarCollapsed, setSidebarCollapsed] = useState(false);

  const [wbA, setWbA] = useState<ParsedWorkbook | null>(null);
  const [wbB, setWbB] = useState<ParsedWorkbook | null>(null);
  const [svnResolverA, setSvnResolverA] = useState<SvnBlameResolver | null>(null);
  const [svnResolverB, setSvnResolverB] = useState<SvnBlameResolver | null>(null);

  const [activeSheetName, setActiveSheetName] = useState<string>('');
  const [sheetSlideDir, setSheetSlideDir] = useState<'left' | 'right' | null>(null);
  const [onlyChangedSheets, setOnlyChangedSheets] = useState(false);

  const [activeFilter, setActiveFilter] = useState<SidebarFilter>('all-diffs');
  const [searchQuery, setSearchQuery] = useState('');
  const [floatingSearchOpen, setFloatingSearchOpen] = useState(false);
  const [onlyDiffColumns, setOnlyDiffColumns] = useState(false);
  const [hiddenComments, setHiddenComments] = useState<Set<string>>(() => new Set());
  const [onlyUnresolved, setOnlyUnresolved] = useState(false);
  const [tableZoom, setTableZoom] = useState(1);
  const [dismissedWarningsBySheet, setDismissedWarningsBySheet] =
    useState<Record<string, boolean>>(dict());

  const diffTableRef = useRef<DiffTableHandle>(null);
  const zoomAnchorRef = useRef<{ clientX: number; clientY: number } | null>(null);
  const floatingSearchInputRef = useRef<HTMLInputElement>(null);

  // Pending jump navigation state
  const [lastPendingId, setLastPendingId] = useState<string | null>(null);
  const [focusedTargetId, setFocusedTargetId] = useState<string | null>(null);
  const [queuedScrollTarget, setQueuedScrollTarget] = useState<{
    sheetName: string;
    domTargetId: string;
    rowId?: string;
    scrollKind: 'cell' | 'row' | 'header';
    nonce: number;
  } | null>(null);

  const [wbDecisions, setWbDecisions] = useState<WorkbookDecisions>({
    bySheet: dict(),
    sheetDecisions: dict(),
  });

  const [exportModalOpen, setExportModalOpen] = useState(false);
  const [problem, setProblem] = useState('');
  const [toast, setToast] = useState<ToastState | null>(null);
  const [updateInfo, setUpdateInfo] = useState<AppUpdateInfo | null>(null);
  const [updateStatus, setUpdateStatus] = useState<AppUpdateStatus | null>(null);
  const [updateDialogOpen, setUpdateDialogOpen] = useState(false);
  const [sheetSvnHover, setSheetSvnHover] = useState<SvnHoverState | null>(null);
  const sheetHoverTimerRef = useRef<number | null>(null);
  const sheetHoverTokenRef = useRef(0);

  const clearSheetSvnHover = useCallback(() => {
    sheetHoverTokenRef.current += 1;
    if (sheetHoverTimerRef.current !== null) {
      window.clearTimeout(sheetHoverTimerRef.current);
      sheetHoverTimerRef.current = null;
    }
    setSheetSvnHover(null);
  }, []);

  const handleSheetIncludeHoverEnter = useCallback(
    (side: CellChoice, sheetName: string, el: HTMLElement) => {
      const resolver = side === 'A' ? svnResolverA : svnResolverB;
      if (!resolver || !resolver.available) return;
      if (sheetHoverTimerRef.current !== null) {
        window.clearTimeout(sheetHoverTimerRef.current);
        sheetHoverTimerRef.current = null;
      }
      const token = ++sheetHoverTokenRef.current;
      const target = { kind: 'sheet' as const, sheetName };
      const cached = resolver.getCached(target);
      const delay = cached ? 60 : 120;
      sheetHoverTimerRef.current = window.setTimeout(() => {
        sheetHoverTimerRef.current = null;
        if (sheetHoverTokenRef.current !== token || !el.isConnected) return;
        const rect = el.getBoundingClientRect();
        const hit = resolver.getCached(target);
        if (hit) {
          setSheetSvnHover({ side, rect, loading: false, result: hit });
          return;
        }
        setSheetSvnHover({ side, rect, loading: true });
        void resolver.resolve(target).then((result) => {
          if (sheetHoverTokenRef.current !== token || !el.isConnected) return;
          setSheetSvnHover({ side, rect: el.getBoundingClientRect(), loading: false, result });
        });
      }, delay);
    },
    [svnResolverA, svnResolverB]
  );

  useEffect(() => clearSheetSvnHover, [clearSheetSvnHover]);

  const toggleTheme = useCallback(() => {
    setTheme((t) => (t === 'dark' ? 'light' : 'dark'));
  }, []);

  const handleZoomIn = useCallback(() => {
    setTableZoom((z) => {
      const nextStep = Math.floor(z * 10 + 1e-6) / 10 + TABLE_ZOOM_STEP;
      return clampTableZoom(nextStep);
    });
  }, []);

  const handleZoomOut = useCallback(() => {
    setTableZoom((z) => {
      const nextStep = Math.ceil(z * 10 - 1e-6) / 10 - TABLE_ZOOM_STEP;
      return clampTableZoom(nextStep);
    });
  }, []);

  const handleResetZoom = useCallback(() => {
    setTableZoom(1);
  }, []);

  useLayoutEffect(() => {
    const root = document.documentElement;
    root.classList.add('theme-switching');
    if (theme === 'dark') {
      root.classList.add('dark');
    } else {
      root.classList.remove('dark');
    }
    // Synchronously flush styles under transition:none so every element switches in one frame
    void root.offsetHeight;
    void nativeSetWindowTheme(theme);

    const raf = window.requestAnimationFrame(() => {
      root.classList.remove('theme-switching');
    });
    return () => {
      window.cancelAnimationFrame(raf);
      root.classList.remove('theme-switching');
    };
  }, [theme]);

  useEffect(() => {
    const syncTheme = () => { void nativeSetWindowTheme(theme); };
    window.addEventListener('pywebviewready', syncTheme);
    return () => window.removeEventListener('pywebviewready', syncTheme);
  }, [theme]);

  useEffect(() => {
    let timer: number | undefined;
    let stopped = false;
    let checking = false;
    let failures = 0;
    const bridgeDeadline = Date.now() + 15000;

    const check = async () => {
      if (stopped || checking) return;
      window.clearTimeout(timer);
      // The API object can exist before the native methods have been injected.
      if (!canCheckForUpdate()) {
        if (Date.now() < bridgeDeadline) timer = window.setTimeout(check, 200);
        return;
      }
      checking = true;
      const info = await nativeCheckForUpdate();
      checking = false;
      if (stopped) return;
      if (info?.hasUpdate) {
        stopped = true;
        setUpdateInfo(info);
        return;
      }
      // Retry transient failures sooner than a confirmed up-to-date result.
      failures = info ? 0 : failures + 1;
      const delay = failures ? [2000, 10000, 60000][failures - 1] : undefined;
      timer = window.setTimeout(check, delay ?? 30 * 60 * 1000);
    };

    window.addEventListener('pywebviewready', check);
    window.addEventListener('online', check);
    void check();
    return () => {
      stopped = true;
      window.clearTimeout(timer);
      window.removeEventListener('pywebviewready', check);
      window.removeEventListener('online', check);
    };
  }, []);

  useEffect(() => {
    if (updateStatus?.status !== 'downloading' && updateStatus?.status !== 'installing') return;
    let canceled = false;
    const timer = window.setInterval(() => {
      void nativeGetUpdateStatus().then((st) => {
        if (!canceled && st) setUpdateStatus(st);
      });
    }, 150);
    return () => {
      canceled = true;
      window.clearInterval(timer);
    };
  }, [updateStatus?.status]);

  const handleStartOrShowUpdate = useCallback(() => {
    if (!updateInfo?.hasUpdate) return;
    setUpdateDialogOpen(true);
    if (updateStatus?.status === 'downloading' || updateStatus?.status === 'installing') {
      return;
    }
    setUpdateStatus({
      status: 'downloading',
      downloaded: 0,
      total: updateInfo.assetSize ?? 0,
      percent: 0,
      version: updateInfo.latestVersion ?? '',
      error: '',
    });
    void nativeStartUpdate().then((res) => {
      if (!res.ok) {
        setUpdateStatus({
          status: 'error',
          downloaded: 0,
          total: updateInfo.assetSize ?? 0,
          percent: 0,
          version: updateInfo.latestVersion ?? '',
          error: res.error || '启动更新失败',
        });
      }
    });
  }, [updateInfo, updateStatus?.status]);

  const showToast = (
    message: string,
    type: 'success' | 'error' = 'success',
    savedPath?: string
  ) => {
    setToast({ message, type, savedPath });
  };

  useEffect(() => {
    if (!toast) return;
    const ms = toast.savedPath ? 8000 : 2800;
    const timer = window.setTimeout(() => setToast(null), ms);
    return () => window.clearTimeout(timer);
  }, [toast]);

  useEffect(() => {
    if (!floatingSearchOpen) return;
    window.requestAnimationFrame(() => {
      floatingSearchInputRef.current?.focus();
      floatingSearchInputRef.current?.select();
    });
  }, [floatingSearchOpen]);

  useEffect(() => {
    const filePath = wbA?.filePath;
    if (!wbA || !filePath || !isDesktopApp()) {
      setSvnResolverA(null);
      return;
    }
    let canceled = false;
    setSvnResolverA(null);
    void nativeSvnGetFileHistory(filePath, SVN_HISTORY_LIMIT).then((history) => {
      if (canceled) return;
      if (!history.available) {
        setSvnResolverA(null);
        return;
      }
      nativeSvnPrefetchRevisions(filePath, getGallopProbeRevisions(history));
      setSvnResolverA(
        createSvnBlameResolver(
          history,
          wbA,
          async (rev) => {
            const res = await nativeSvnCatRevision(filePath, rev);
            if (!res.ok || !res.base64) {
              return {
                ok: false,
                notFound: res.notFound,
                error: res.error || '读取历史版本失败',
              };
            }
            return { ok: true, buffer: base64ToArrayBuffer(res.base64) };
          },
          (revs) => nativeSvnPrefetchRevisions(filePath, revs)
        )
      );
    });
    return () => {
      canceled = true;
    };
  }, [wbA]);

  useEffect(() => {
    const filePath = wbB?.filePath;
    if (!wbB || !filePath || !isDesktopApp()) {
      setSvnResolverB(null);
      return;
    }
    let canceled = false;
    setSvnResolverB(null);
    void nativeSvnGetFileHistory(filePath, SVN_HISTORY_LIMIT).then((history) => {
      if (canceled) return;
      if (!history.available) {
        setSvnResolverB(null);
        return;
      }
      nativeSvnPrefetchRevisions(filePath, getGallopProbeRevisions(history));
      setSvnResolverB(
        createSvnBlameResolver(
          history,
          wbB,
          async (rev) => {
            const res = await nativeSvnCatRevision(filePath, rev);
            if (!res.ok || !res.base64) {
              return {
                ok: false,
                notFound: res.notFound,
                error: res.error || '读取历史版本失败',
              };
            }
            return { ok: true, buffer: base64ToArrayBuffer(res.base64) };
          },
          (revs) => nativeSvnPrefetchRevisions(filePath, revs)
        )
      );
    });
    return () => {
      canceled = true;
    };
  }, [wbB]);

  const svnResolvers = useMemo(
    () => ({ A: svnResolverA, B: svnResolverB }),
    [svnResolverA, svnResolverB]
  );

  const wbDiff = useMemo(() => {
    if (!wbA || !wbB) return null;
    return computeWorkbookDiff(wbA, wbB);
  }, [wbA, wbB]);

  useEffect(() => {
    setHiddenComments(new Set());
    if (!wbDiff) {
      setExportModalOpen(false);
      setWbDecisions({ bySheet: dict(), sheetDecisions: dict() });
      setActiveSheetName('');
      setLastPendingId(null);
      setFocusedTargetId(null);
      setQueuedScrollTarget(null);
      setFloatingSearchOpen(false);
      return;
    }

    setExportModalOpen(false);
    setOnlyDiffColumns(false);
    setWbDecisions(createInitialWorkbookDecisions(wbDiff));
    setDismissedWarningsBySheet(dict());
    setOnlyChangedSheets(false);
    setOnlyUnresolved(false);
    setSearchQuery('');
    setLastPendingId(null);
    setFocusedTargetId(null);
    setQueuedScrollTarget(null);

    const firstChanged =
      wbDiff.sheetNames.find((name) => wbDiff.sheets[name].hasChanges) ??
      wbDiff.sheetNames[0] ??
      '';
    setSheetSlideDir(null);
    setActiveSheetName(firstChanged);

    const entry = wbDiff.sheets[firstChanged];
    if (entry) {
      const diffRows =
        entry.diff.stats.conflictRows + entry.diff.stats.addedBRows + entry.diff.stats.onlyARows;
      setActiveFilter(diffRows > 0 ? 'all-diffs' : 'all');
    }
  }, [wbDiff]);

  const activeEntry =
    wbDiff && activeSheetName && wbDiff.sheets[activeSheetName]
      ? wbDiff.sheets[activeSheetName]
      : wbDiff && wbDiff.sheetNames[0]
        ? wbDiff.sheets[wbDiff.sheetNames[0]]
        : null;

  const activeDiff = activeEntry?.diff ?? null;
  const activeSheetKey = activeEntry?.sheetName ?? '';

  // Gently pre-resolve top diff targets on the active sheet in the background so hover feels instant
  useEffect(() => {
    clearSheetSvnHover();
    if (!activeEntry) return;
    if (!svnResolverA && !svnResolverB) return;

    const { sheetName, diff, presence } = activeEntry;
    const colByKey = new Map(diff.columns.map((c) => [c.key, c]));
    const queue: Array<{
      side: 'A' | 'B';
      resolver: SvnBlameResolver;
      target: import('./types').SvnBlameTarget;
    }> = [];

    const pushSide = (side: 'A' | 'B', target: import('./types').SvnBlameTarget) => {
      const resolver = side === 'A' ? svnResolverA : svnResolverB;
      if (resolver?.available) {
        queue.push({ side, resolver, target });
      }
    };

    const pushBoth = (make: (side: 'A' | 'B') => import('./types').SvnBlameTarget) => {
      pushSide('A', make('A'));
      pushSide('B', make('B'));
    };

    if (presence !== 'both') {
      pushSide(presence === 'only-a' ? 'A' : 'B', { kind: 'sheet', sheetName });
    } else {
      if (diff.idHeaderDiff && diff.columns[0]) {
        const idCol = diff.columns[0];
        pushBoth((side) => ({
          kind: 'header-name',
          sheetName,
          colKey: idCol.key,
          sourceColKey: (side === 'A' ? idCol.sourceKeyA : idCol.sourceKeyB) ?? idCol.key,
          isIdCol: true,
          schemaRowId: diff.schemaRowId,
          schemaFieldId: idCol.schemaFieldId,
        }));
      }

      for (const col of diff.columns) {
        if (!col.isIdCol && col.source !== 'both') {
          const side: 'A' | 'B' = col.source === 'only-a' ? 'A' : 'B';
          pushSide(side, {
            kind: 'column',
            sheetName,
            colKey: col.key,
            sourceColKey: (side === 'A' ? col.sourceKeyA : col.sourceKeyB) ?? col.key,
            isIdCol: false,
            schemaRowId: diff.schemaRowId,
            schemaFieldId: col.schemaFieldId,
          });
        }
        if (col.headerNameDiff) {
          pushBoth((side) => ({
            kind: 'header-name',
            sheetName,
            colKey: col.key,
            sourceColKey: (side === 'A' ? col.sourceKeyA : col.sourceKeyB) ?? col.key,
            isIdCol: col.isIdCol,
            schemaRowId: diff.schemaRowId,
            schemaFieldId: col.schemaFieldId,
          }));
        }
        if (col.headerCommentDiff.isDifferent) {
          pushBoth((side) => ({
            kind: 'header-comment',
            sheetName,
            colKey: col.key,
            sourceColKey: (side === 'A' ? col.sourceKeyA : col.sourceKeyB) ?? col.key,
            isIdCol: col.isIdCol,
            schemaRowId: diff.schemaRowId,
            schemaFieldId: col.schemaFieldId,
          }));
        }
      }

      const MAX_PREWARM_ITEMS = 24;
      let itemCount = 0;
      for (const row of diff.rows) {
        if (itemCount >= MAX_PREWARM_ITEMS) break;
        if (row.status === 'only-a' || row.status === 'added-b') {
          itemCount++;
          pushSide(row.status === 'only-a' ? 'A' : 'B', {
            kind: 'row',
            sheetName,
            rowId: row.id,
          });
          continue;
        }
        for (const colKey of row.diffColKeys) {
          if (itemCount >= MAX_PREWARM_ITEMS) break;
          const col = colByKey.get(colKey);
          if (!col) continue;
          itemCount++;
          pushBoth((side) => ({
            kind: 'cell',
            sheetName,
            rowId: row.id,
            colKey: col.key,
            sourceColKey: (side === 'A' ? col.sourceKeyA : col.sourceKeyB) ?? col.key,
            isIdCol: col.isIdCol,
            schemaRowId: diff.schemaRowId,
            schemaFieldId: col.schemaFieldId,
          }));
        }
        for (const colKey of row.commentDiffColKeys) {
          if (itemCount >= MAX_PREWARM_ITEMS) break;
          const col = colByKey.get(colKey);
          if (!col) continue;
          itemCount++;
          pushBoth((side) => ({
            kind: 'cell-comment',
            sheetName,
            rowId: row.id,
            colKey: col.key,
            sourceColKey: (side === 'A' ? col.sourceKeyA : col.sourceKeyB) ?? col.key,
            isIdCol: col.isIdCol,
            schemaRowId: diff.schemaRowId,
            schemaFieldId: col.schemaFieldId,
          }));
        }
      }
    }

    if (queue.length === 0) return;

    let canceled = false;
    const yieldFrame = () =>
      new Promise<void>((resolve) => {
        window.setTimeout(resolve, 20);
      });

    void (async () => {
      // Wait briefly so initial paint and parallel SVN prefetch get a head start
      await new Promise<void>((resolve) => {
        window.setTimeout(resolve, 250);
      });
      for (const item of queue) {
        if (canceled) return;
        if (!item.resolver.getCached(item.target)) {
          await item.resolver.resolve(item.target);
          if (canceled) return;
          await yieldFrame();
        }
      }
    })();

    return () => {
      canceled = true;
    };
  }, [activeEntry, svnResolverA, svnResolverB, clearSheetSvnHover]);
  const activeDecisions =
    (activeSheetKey && wbDecisions.bySheet[activeSheetKey]) || EMPTY_SHEET_DECISIONS;
  const activeSheetDecision: SheetDecision = activeSheetKey
    ? (wbDecisions.sheetDecisions[activeSheetKey] ??
      (activeEntry?.presence === 'both' ? 'include' : 'pending'))
    : 'include';

  const handleSelectSheet = (sheetName: string) => {
    if (!wbDiff || !wbDiff.sheets[sheetName]) return;
    if (sheetName !== activeSheetName) {
      const prevIdx = wbDiff.sheetNames.indexOf(activeSheetName);
      const nextIdx = wbDiff.sheetNames.indexOf(sheetName);
      setSheetSlideDir(nextIdx >= prevIdx ? 'right' : 'left');
    }
    setActiveSheetName(sheetName);
    setOnlyUnresolved(false);
    setSearchQuery('');
    setFocusedTargetId(null);

    const entry = wbDiff.sheets[sheetName];
    const diffRows =
      entry.diff.stats.conflictRows + entry.diff.stats.addedBRows + entry.diff.stats.onlyARows;
    setActiveFilter(diffRows > 0 ? 'all-diffs' : 'all');
  };

  const applyParsedWorkbook = (slot: 'A' | 'B', parsed: ParsedWorkbook) => {
    if (slot === 'A') {
      setWbA(parsed);
      showToast(`已载入表 A：${parsed.fileName}`);
    } else {
      setWbB(parsed);
      showToast(`已载入表 B：${parsed.fileName}`);
    }
  };

  const handleFileSelected = async (slot: 'A' | 'B', file: File) => {
    const ext = file.name.split('.').pop()?.toLowerCase();
    if (!ext || !['xlsx', 'xls', 'csv'].includes(ext)) {
      showToast('仅支持 .xlsx / .xls / .csv', 'error');
      return;
    }
    try {
      const parsed = await parseExcelFile(file);
      applyParsedWorkbook(slot, parsed);
    } catch (err) {
      console.error(err);
      setProblem(err instanceof Error ? err.message : '解析失败，请检查文件内容。');
    }
  };

  const handlePickFileClick = async (slot: 'A' | 'B', fallbackInput: HTMLInputElement | null) => {
    if (isDesktopApp()) {
      const title = slot === 'A' ? '选择表 A' : '选择表 B';
      const result = await nativePickExcelFile(title, slot);
      if (!result || result.canceled) return;
      if (result.error) {
        showToast(result.error, 'error');
        return;
      }
      if (result.base64 && result.name) {
        try {
          const buf = base64ToArrayBuffer(result.base64);
          const parsed = parseExcelBuffer(buf, result.name, result.size);
          if (result.path) parsed.filePath = result.path;
          applyParsedWorkbook(slot, parsed);
        } catch (err) {
          console.error(err);
          setProblem(err instanceof Error ? err.message : '解析失败，请检查文件内容。');
        }
      }
      return;
    }
    fallbackInput?.click();
  };

  const handleClearSlot = (slot: 'A' | 'B') => {
    if (slot === 'A') setWbA(null);
    else setWbB(null);
  };

  const updateActiveSheetDecisions = (updater: (prev: MergeDecisions) => MergeDecisions) => {
    if (!activeSheetKey || !activeDiff || !activeEntry) return;
    setWbDecisions((prev) => {
      const current =
        prev.bySheet[activeSheetKey] ?? createInitialDecisions(activeDiff, activeEntry.presence);
      return {
        ...prev,
        bySheet: withEntry(prev.bySheet, activeSheetKey, updater(current)),
      };
    });
  };

  const handleChooseCell = (rowId: string, colKey: string, choice: CellChoice) => {
    const key = makeCellKey(rowId, colKey);
    updateActiveSheetDecisions((prev) => ({
      ...prev,
      cellChoices: withEntry(prev.cellChoices, key, choice),
    }));
  };

  const handleChooseCellComment = (rowId: string, colKey: string, choice: CellChoice) => {
    const key = makeCellKey(rowId, colKey);
    updateActiveSheetDecisions((prev) => ({
      ...prev,
      cellCommentChoices: withEntry(prev.cellCommentChoices, key, choice),
    }));
  };

  const handleToggleRowInclude = (rowId: string, include: boolean) => {
    updateActiveSheetDecisions((prev) => ({
      ...prev,
      rowIncludes: withEntry(prev.rowIncludes, rowId, include),
    }));
  };

  const handleToggleColumnInclude = (colKey: string, include: boolean) => {
    updateActiveSheetDecisions((prev) => ({
      ...prev,
      columnIncludes: withEntry(prev.columnIncludes, colKey, include),
    }));
  };

  const handleChooseHeaderName = (colKey: string, choice: CellChoice) => {
    updateActiveSheetDecisions((prev) => ({
      ...prev,
      headerNameChoices: withEntry(prev.headerNameChoices, colKey, choice),
    }));
  };

  const handleChooseHeaderComment = (colKey: string, choice: CellChoice) => {
    updateActiveSheetDecisions((prev) => ({
      ...prev,
      headerCommentChoices: withEntry(prev.headerCommentChoices, colKey, choice),
    }));
  };

  const handleSetSheetDecision = (sheetName: string, decision: SheetDecision) => {
    setWbDecisions((prev) => ({
      ...prev,
      sheetDecisions: withEntry(prev.sheetDecisions, sheetName, decision),
    }));
  };

  const getSideIncludeTargets = useCallback(
    (side: 'A' | 'B') => {
      if (!activeDiff || !activeEntry) {
        return { approveSheet: false, rowIds: [] as string[], colKeys: [] as string[] };
      }
      const rowStatus = side === 'A' ? 'only-a' : 'added-b';
      const colSource = side === 'A' ? 'only-a' : 'only-b';

      if (activeEntry.presence === rowStatus) {
        const rowIds = activeDiff.rows
          .filter((r) => activeDecisions.rowIncludes[r.id] !== true)
          .map((r) => r.id);
        return {
          approveSheet: activeSheetDecision !== 'include',
          rowIds,
          colKeys: [] as string[],
        };
      }

      if (activeEntry.presence !== 'both') {
        return { approveSheet: false, rowIds: [] as string[], colKeys: [] as string[] };
      }

      const q = searchQuery.trim().toLowerCase();
      const rowIds: string[] = [];
      for (const row of activeDiff.rows) {
        if (row.status !== rowStatus) continue;
        if (q && !matchesSearch(row, q)) continue;
        const current = activeDecisions.rowIncludes[row.id];
        if (onlyUnresolved ? current === undefined : current !== true) {
          rowIds.push(row.id);
        }
      }

      const colKeys: string[] = [];
      if (!q) {
        for (const col of activeDiff.columns) {
          if (col.isIdCol || col.source !== colSource) continue;
          const current = activeDecisions.columnIncludes[col.key];
          if (onlyUnresolved ? current === undefined : current !== true) {
            colKeys.push(col.key);
          }
        }
      }

      return { approveSheet: false, rowIds, colKeys };
    },
    [activeDiff, activeEntry, activeDecisions, activeSheetDecision, searchQuery, onlyUnresolved]
  );

  const canIncludeAllA = useMemo(() => {
    const t = getSideIncludeTargets('A');
    return t.approveSheet || t.rowIds.length > 0 || t.colKeys.length > 0;
  }, [getSideIncludeTargets]);

  const canIncludeAllB = useMemo(() => {
    const t = getSideIncludeTargets('B');
    return t.approveSheet || t.rowIds.length > 0 || t.colKeys.length > 0;
  }, [getSideIncludeTargets]);

  const handleIncludeAllSide = (side: 'A' | 'B') => {
    if (!activeSheetKey || !activeDiff || !activeEntry) return;
    const { approveSheet, rowIds, colKeys } = getSideIncludeTargets(side);
    if (!approveSheet && rowIds.length === 0 && colKeys.length === 0) return;

    if (approveSheet) {
      handleSetSheetDecision(activeSheetKey, 'include');
    }
    if (rowIds.length > 0 || colKeys.length > 0) {
      updateActiveSheetDecisions((prev) => {
        const nextRows = dict(prev.rowIncludes);
        for (const id of rowIds) nextRows[id] = true;
        const nextCols = dict(prev.columnIncludes);
        for (const key of colKeys) nextCols[key] = true;
        return {
          ...prev,
          rowIncludes: nextRows,
          columnIncludes: nextCols,
        };
      });
    }

    const total = rowIds.length + colKeys.length + (approveSheet ? 1 : 0);
    showToast(`已保留 ${total} 项「仅 ${side}」`);
  };

  const handleResetActiveSheet = () => {
    if (!activeDiff || !activeSheetKey || !activeEntry) return;
    setWbDecisions((prev) => ({
      ...prev,
      bySheet: withEntry(
        prev.bySheet,
        activeSheetKey,
        createInitialDecisions(activeDiff, activeEntry.presence)
      ),
      sheetDecisions: withEntry(
        prev.sheetDecisions,
        activeSheetKey,
        activeEntry.presence === 'both' ? 'include' : 'pending'
      ),
    }));
    setFocusedTargetId(null);
    showToast(`已重置「${activeSheetKey}」`);
  };

  const review = useMemo(() => createReviewIndex(wbDiff), [wbDiff]);
  const workbookMetrics = useMemo(() => review(wbDecisions), [review, wbDecisions]);

  // An exclusive sheet is decided as a whole, so all its rows are pending together.
  const filterDecisions =
    onlyUnresolved && activeSheetDecision !== 'pending' ? activeDecisions : null;
  const filteredRows = useMemo(() => {
    if (!activeDiff) return [];
    const q = searchQuery.trim().toLowerCase();

    const context =
      activeEntry?.presence === 'both'
        ? activeDiff.columns.filter(
            (c) =>
              c.source !== 'both' &&
              (!filterDecisions || filterDecisions.columnIncludes[c.key] === undefined)
          )
        : [];
    return activeDiff.rows.filter((row) => {
      const preview = hasColumnContext(row, context);
      if (activeFilter === 'all-diffs' && row.status === 'same' && !preview) return false;
      if (activeFilter !== 'all-diffs' && activeFilter !== 'all' && row.status !== activeFilter)
        return false;
      if (filterDecisions && !preview) {
        const pending =
          row.status === 'conflict'
            ? row.diffColKeys.some((key) => !filterDecisions.cellChoices[makeCellKey(row.id, key)]) ||
              row.commentDiffColKeys.some(
                (key) => !filterDecisions.cellCommentChoices[makeCellKey(row.id, key)]
              )
            : row.status !== 'same' && filterDecisions.rowIncludes[row.id] === undefined;
        if (!pending) return false;
      }

      return !q || matchesSearch(row, q);
    });
  }, [activeDiff, activeEntry?.presence, activeFilter, searchQuery, filterDecisions]);

  const visibleColumns = useMemo(() => {
    if (!activeDiff) return [];
    if (filterDecisions) {
      const pendingKeys = new Set<string>();
      for (const row of activeDiff.rows) {
        for (const key of row.diffColKeys) {
          if (!filterDecisions.cellChoices[makeCellKey(row.id, key)]) pendingKeys.add(key);
        }
        for (const key of row.commentDiffColKeys) {
          if (!filterDecisions.cellCommentChoices[makeCellKey(row.id, key)]) pendingKeys.add(key);
        }
      }
      const pendingRows = activeDiff.rows.some(
        (row) =>
          (row.status === 'only-a' || row.status === 'added-b') &&
          filterDecisions.rowIncludes[row.id] === undefined
      );
      return activeDiff.columns.filter(
        (c) =>
          c.isIdCol ||
          pendingKeys.has(c.key) ||
          (c.headerNameDiff && !filterDecisions.headerNameChoices[c.key]) ||
          (c.headerCommentDiff.isDifferent && !filterDecisions.headerCommentChoices[c.key]) ||
          (c.source !== 'both' && filterDecisions.columnIncludes[c.key] === undefined) ||
          (pendingRows &&
            (!onlyDiffColumns ||
              c.source !== 'both' ||
              c.conflictCount > 0 ||
              !!c.headerNameDiff ||
              pendingKeys.size === 0))
      );
    }
    if (!onlyDiffColumns) return activeDiff.columns;
    const cols = activeDiff.columns.filter(
      (c) =>
        c.isIdCol ||
        c.conflictCount > 0 ||
        c.source !== 'both' ||
        !!c.headerNameDiff ||
        c.headerCommentDiff?.isDifferent
    );
    return cols.length > 1 || activeDiff.columns[0]?.headerCommentDiff?.isDifferent
      ? cols
      : activeDiff.columns;
  }, [activeDiff, onlyDiffColumns, filterDecisions]);

  const commentKeys = useMemo(() => (activeDiff ? getCommentKeys(activeDiff) : []), [activeDiff]);
  const commentsHidden = commentKeys.length
    ? commentKeys.every((key) => hiddenComments.has(key))
    : hiddenComments.size > 0;
  const toggleComment = (key: string) => {
    setHiddenComments((previous) => {
      const next = new Set(previous);
      if (!next.delete(key)) next.add(key);
      return next;
    });
  };

  // Execute queued scroll once target sheet/filter finishes rendering
  useEffect(() => {
    if (!queuedScrollTarget) return;
    if (queuedScrollTarget.sheetName !== activeSheetKey) return;

    const { domTargetId, scrollKind } = queuedScrollTarget;
    setFocusedTargetId(null);
    let raf2 = 0;
    const raf1 = window.requestAnimationFrame(() => {
      raf2 = window.requestAnimationFrame(() => {
        setFocusedTargetId(domTargetId);
        diffTableRef.current?.scrollToTarget(domTargetId, scrollKind, queuedScrollTarget.rowId);
        setQueuedScrollTarget(null);
      });
    });
    return () => {
      window.cancelAnimationFrame(raf1);
      window.cancelAnimationFrame(raf2);
    };
  }, [queuedScrollTarget, activeSheetKey, activeFilter, searchQuery]);

  // Jump to Prev (-1) or Next (+1) remaining pending item across the entire workbook
  const handleJumpPending = useCallback(
    (direction: 1 | -1) => {
      const list = workbookMetrics.targets();
      if (list.length === 0) return;

      const currentIndex = lastPendingId ? list.findIndex((item) => item.id === lastPendingId) : -1;

      let nextIndex: number;
      if (currentIndex >= 0) {
        nextIndex = (currentIndex + direction + list.length) % list.length;
      } else {
        const firstOnActive = list.findIndex((item) => item.sheetName === activeSheetKey);
        if (direction === 1) {
          nextIndex = firstOnActive >= 0 ? firstOnActive : 0;
        } else {
          nextIndex = list.length - 1;
        }
      }

      const target = list[nextIndex];
      setLastPendingId(target.id);

      if (target.sheetName !== activeSheetKey) {
        if (wbDiff) {
          const prevIdx = wbDiff.sheetNames.indexOf(activeSheetKey);
          const nextIdx = wbDiff.sheetNames.indexOf(target.sheetName);
          setSheetSlideDir(nextIdx >= prevIdx ? 'right' : 'left');
        }
        setActiveSheetName(target.sheetName);
        setOnlyUnresolved(false);
        setSearchQuery('');
        const targetEntry = wbDiff?.sheets[target.sheetName];
        const targetDiffRows = targetEntry
          ? targetEntry.diff.stats.conflictRows +
            targetEntry.diff.stats.addedBRows +
            targetEntry.diff.stats.onlyARows
          : 0;
        setActiveFilter(targetDiffRows > 0 ? 'all-diffs' : 'all');
      } else if (target.kind === 'cell') {
        if (activeFilter === 'only-a' || activeFilter === 'added-b') {
          setActiveFilter('all-diffs');
        }
        if (searchQuery.trim() !== '') {
          setSearchQuery('');
        }
      } else if (target.kind === 'row') {
        if (activeFilter === 'only-a' || activeFilter === 'added-b') {
          setActiveFilter('all-diffs');
        }
        if (searchQuery.trim() !== '') {
          setSearchQuery('');
        }
      } else if (target.kind === 'header') {
        if (activeFilter === 'only-a' || activeFilter === 'added-b') setActiveFilter('all');
        if (searchQuery.trim() !== '') {
          setSearchQuery('');
        }
      }

      if (target.kind !== 'sheet' && target.domTargetId) {
        setQueuedScrollTarget({
          sheetName: target.sheetName,
          domTargetId: target.domTargetId,
          rowId: target.rowId,
          scrollKind: target.kind,
          nonce: Date.now(),
        });
      } else {
        setFocusedTargetId(null);
      }
    },
    [wbDiff, workbookMetrics.targets, lastPendingId, activeSheetKey, activeFilter, searchQuery]
  );

  // Ctrl + Wheel zooms ONLY the spreadsheet table (and prevents WebView2 whole-window zoom)
  useEffect(() => {
    const onWheel = (e: WheelEvent) => {
      if (!(e.ctrlKey || e.metaKey)) return;
      e.preventDefault();
      if (!wbDiff || exportModalOpen || e.deltaY === 0) return;

      zoomAnchorRef.current = { clientX: e.clientX, clientY: e.clientY };

      if (Math.abs(e.deltaY) >= 40) {
        // Discrete mouse wheel notch: crisp 10% Excel-like steps
        const dir = e.deltaY < 0 ? 1 : -1;
        setTableZoom((z) => {
          const snapped =
            dir > 0
              ? Math.floor(z * 10 + 1e-6) / 10 + TABLE_ZOOM_STEP
              : Math.ceil(z * 10 - 1e-6) / 10 - TABLE_ZOOM_STEP;
          return clampTableZoom(snapped);
        });
      } else {
        // Precision trackpad pinch-to-zoom
        const delta = -e.deltaY * 0.005;
        setTableZoom((z) => clampTableZoom(z + delta));
      }
    };

    window.addEventListener('wheel', onWheel, { passive: false });
    return () => window.removeEventListener('wheel', onWheel);
  }, [wbDiff, exportModalOpen]);

  // Global keyboard shortcuts: Ctrl+F search; Ctrl++/Ctrl+-/Ctrl+0 table zoom; F8 / Alt+Up/Down pending navigation
  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.ctrlKey || e.metaKey) {
        const key = e.key;
        if (key.toLowerCase() === 'f') {
          if (!wbDiff) return;
          e.preventDefault();
          setFloatingSearchOpen(true);
          window.requestAnimationFrame(() => {
            floatingSearchInputRef.current?.focus();
            floatingSearchInputRef.current?.select();
          });
          return;
        }
        if (key === '=' || key === '+') {
          e.preventDefault();
          if (wbDiff && !exportModalOpen) handleZoomIn();
          return;
        }
        if (key === '-' || key === '_') {
          e.preventDefault();
          if (wbDiff && !exportModalOpen) handleZoomOut();
          return;
        }
        if (key === '0') {
          e.preventDefault();
          if (wbDiff && !exportModalOpen) handleResetZoom();
          return;
        }
      }

      if (e.key === 'Escape' && floatingSearchOpen) {
        e.preventDefault();
        setFloatingSearchOpen(false);
        return;
      }

      if (exportModalOpen || floatingSearchOpen || workbookMetrics.pendingCount === 0) {
        return;
      }
      if ((e.key === 'F8' && !e.shiftKey) || (e.altKey && e.key === 'ArrowDown')) {
        e.preventDefault();
        handleJumpPending(1);
      } else if ((e.key === 'F8' && e.shiftKey) || (e.altKey && e.key === 'ArrowUp')) {
        e.preventDefault();
        handleJumpPending(-1);
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [
    wbDiff,
    exportModalOpen,
    floatingSearchOpen,
    workbookMetrics.pendingCount,
    handleJumpPending,
    handleZoomIn,
    handleZoomOut,
    handleResetZoom,
  ]);

  const handleConfirmExport = async (options: {
    fileName: string;
    includeChangeLogSheet: boolean;
  }) => {
    if (!wbDiff || workbookMetrics.pendingCount || !workbookMetrics.includedSheetCount) return;

    const finalName = options.fileName.toLowerCase().endsWith('.xlsx')
      ? options.fileName
      : `${options.fileName}.xlsx`;

    try {
      if (isDesktopApp()) {
        const bytes = buildMergedWorkbookBytesMulti({
          wbDiff,
          decisions: wbDecisions,
          includeChangeLogSheet: options.includeChangeLogSheet,
        });
        const res = await nativeSaveExcelFile(finalName, bytes);
        if (!res || res.canceled) return;
        if (res.error) {
          showToast(`导出失败：${res.error}`, 'error');
          return;
        }
        setExportModalOpen(false);
        const savedName = res.path?.split(/[\\/]/).pop() ?? finalName;
        showToast(`已保存 ${savedName}`, 'success', res.path);
      } else {
        exportMergedWorkbookMulti({
          wbDiff,
          decisions: wbDecisions,
          fileName: finalName,
          includeChangeLogSheet: options.includeChangeLogSheet,
        });
        setExportModalOpen(false);
        showToast(`已导出 ${finalName}`);
      }
    } catch (err) {
      console.error(err);
      setExportModalOpen(false);
      setProblem(err instanceof Error ? err.message : '导出失败');
    }
  };

  const pendingTotalItems = workbookMetrics.pendingCount;
  const warningsDismissed = activeSheetKey
    ? Boolean(dismissedWarningsBySheet[activeSheetKey])
    : false;
  const isSheetDimmed = activeSheetDecision === 'exclude';

  return (
    <div
      className="flex h-screen w-screen overflow-hidden bg-sidebar text-foreground"
      onDragOver={(e) => e.preventDefault()}
      onDrop={(e) => e.preventDefault()}
    >
      {wbDiff && (
        <Sidebar
          collapsed={sidebarCollapsed}
          theme={theme}
          onToggleTheme={toggleTheme}
          updateInfo={updateInfo}
          updateStatus={updateStatus}
          onClickUpdate={handleStartOrShowUpdate}
          wbA={wbA}
          wbB={wbB}
          wbDiff={wbDiff}
          activeSheetName={activeSheetKey}
          activeDiff={activeDiff}
          activeFilter={activeFilter}
          onSelectFilter={(f) => {
            setActiveFilter(f);
            setOnlyUnresolved(false);
            setFocusedTargetId(null);
          }}
          canIncludeAllA={canIncludeAllA}
          canIncludeAllB={canIncludeAllB}
          onIncludeAllSide={handleIncludeAllSide}
          onFileSelected={handleFileSelected}
          onPickFileClick={handlePickFileClick}
          onClearSlot={handleClearSlot}
          totalResolvedDiffCells={workbookMetrics.totalResolvedItems}
          totalDiffCells={workbookMetrics.totalDecisionItems}
          pendingTotalItems={pendingTotalItems}
          completedSheetCount={workbookMetrics.completedSheetCount}
          onJumpPending={handleJumpPending}
          canExport={pendingTotalItems === 0 && workbookMetrics.includedSheetCount > 0}
          onOpenExport={() => setExportModalOpen(true)}
        />
      )}

      {/* T3 Code Signature Inset Rounded Workspace Panel (borderless on initial file picker screen) */}
      <main
        className={cn(
          'relative flex min-w-0 flex-1 flex-col overflow-hidden bg-background',
          wbDiff && 'my-1.5 mr-1.5 rounded-xl border border-border shadow-xs',
          wbDiff && sidebarCollapsed && 'ml-1.5'
        )}
      >
        {/* Unified Top Action Bar */}
        <header
          className={cn(
            'flex h-12 shrink-0 items-center justify-between gap-3 px-3.5',
            wbDiff && 'border-b border-border'
          )}
        >
          <div className="flex min-w-0 items-center gap-2.5">
            {wbDiff && (
              <Button
                variant="ghost"
                size="icon-sm"
                title={sidebarCollapsed ? '展开侧边栏' : '收起侧边栏'}
                onClick={() => setSidebarCollapsed((c) => !c)}
              >
                <PanelLeft className="size-4" />
              </Button>
            )}

            {activeEntry && (
              <span className="truncate text-[15px] font-semibold tracking-tight text-foreground">
                {activeEntry.sheetName}
              </span>
            )}

            {/* Search box grouped with sheet name in top-left of table */}
            {activeDiff && (
              <div className="flex h-8 w-56 items-center gap-2 rounded-md border border-input bg-card px-2.5 transition-colors focus-within:border-ring">
                <Search className="size-3.5 shrink-0 text-muted-foreground" />
                <input
                  type="text"
                  value={searchQuery}
                  onChange={(e) => setSearchQuery(e.target.value)}
                  placeholder="搜索 ID / 内容 (Ctrl+F)"
                  className="w-full bg-transparent text-[13px] font-medium text-foreground outline-none placeholder:text-muted-foreground"
                />
                {searchQuery && (
                  <button
                    type="button"
                    onClick={() => setSearchQuery('')}
                    aria-label="清空"
                    className="cursor-pointer text-muted-foreground hover:text-foreground"
                  >
                    <X className="size-3.5" />
                  </button>
                )}
              </div>
            )}
          </div>

          <div className="flex shrink-0 items-center gap-2">
            {wbDiff && activeDiff ? (
              <>
                <TableToggle
                  pressed={commentsHidden}
                  onClick={() =>
                    setHiddenComments(
                      commentsHidden
                        ? new Set()
                        : new Set(
                            wbDiff.sheetNames.flatMap((name) =>
                              getCommentKeys(wbDiff.sheets[name].diff)
                            )
                          )
                    )
                  }
                >
                  隐藏批注
                </TableToggle>
                <TableToggle
                  pressed={onlyUnresolved}
                  onClick={() => {
                    if (
                      !onlyUnresolved &&
                      (activeFilter === 'only-a' || activeFilter === 'added-b')
                    ) {
                      setActiveFilter('all-diffs');
                    }
                    setOnlyUnresolved((v) => !v);
                    setFocusedTargetId(null);
                  }}
                >
                  仅未选
                </TableToggle>
                <TableToggle
                  pressed={onlyDiffColumns}
                  onClick={() => {
                    setOnlyDiffColumns((v) => !v);
                    setFocusedTargetId(null);
                  }}
                >
                  仅差异列
                </TableToggle>
              </>
            ) : (
              <div className="flex items-center gap-2">
                <UpdateButton
                  updateInfo={updateInfo}
                  updateStatus={updateStatus}
                  onClick={handleStartOrShowUpdate}
                />
                <Button
                  variant="ghost"
                  size="icon-sm"
                  title={theme === 'dark' ? '切换浅色主题' : '切换深色主题'}
                  onClick={toggleTheme}
                >
                  {theme === 'dark' ? <Sun className="size-4" /> : <Moon className="size-4" />}
                </Button>
              </div>
            )}
          </div>
        </header>

        {!wbDiff || !activeEntry || !activeDiff ? (
          <DropZoneStage
            wbA={wbA}
            wbB={wbB}
            onFileSelected={handleFileSelected}
            onPickFileClick={handlePickFileClick}
            onClearSlot={handleClearSlot}
          />
        ) : (
          <>
            {activeEntry.presence !== 'both' && (
              <div
                data-source={activeEntry.presence === 'only-a' ? 'A' : 'B'}
                className="diff-frame mx-2 my-1.5 flex items-center justify-between gap-3 rounded-lg bg-[var(--diff-tint)] px-4 py-2.5 text-[13.5px]"
              >
                <div className="flex items-center gap-2.5">
                  <Badge variant={activeEntry.presence === 'only-a' ? 'info' : 'purple'}>
                    {activeEntry.presence === 'only-a' ? '仅表 A' : '仅表 B'}
                    {activeSheetDecision === 'pending' && ' · 待决'}
                  </Badge>
                  <span className="font-semibold text-foreground">{activeEntry.sheetName}</span>
                  <span className="text-xs font-medium text-muted-foreground">
                    {activeDiff.stats.totalRows} 行
                  </span>
                </div>
                <InclusionButtons
                  subject={`页签「${activeEntry.sheetName}」`}
                  decision={
                    activeSheetDecision === 'pending'
                      ? undefined
                      : activeSheetDecision === 'include'
                  }
                  onDecide={(include) =>
                    handleSetSheetDecision(activeEntry.sheetName, include ? 'include' : 'exclude')
                  }
                  suppressIncludeTitle={Boolean(
                    (activeEntry.presence === 'only-a' ? svnResolverA : svnResolverB)?.available
                  )}
                  onIncludeMouseEnter={(el) =>
                    handleSheetIncludeHoverEnter(
                      activeEntry.presence === 'only-a' ? 'A' : 'B',
                      activeEntry.sheetName,
                      el
                    )
                  }
                  onIncludeMouseLeave={clearSheetSvnHover}
                />
              </div>
            )}

            {activeDiff.warnings.length > 0 && !warningsDismissed && (
              <div className="flex items-start justify-between gap-3 border-b border-[var(--diff-warn-border)] bg-[var(--diff-warn-bg)] px-3.5 py-2 text-xs">
                <div className="flex items-start gap-2">
                  <AlertCircle className="mt-0.5 size-3.5 shrink-0 text-[var(--diff-warn)]" />
                  <ul className="m-0 flex flex-col gap-0.5 pl-3.5">
                    {activeDiff.warnings.map((w, i) => (
                      <li key={i}>{w}</li>
                    ))}
                  </ul>
                </div>
                <Button
                  variant="ghost"
                  size="icon-xs"
                  onClick={() =>
                    setDismissedWarningsBySheet((prev) =>
                      dict({
                        ...prev,
                        [activeEntry.sheetName]: true,
                      })
                    )
                  }
                  aria-label="关闭"
                >
                  <X className="size-3" />
                </Button>
              </div>
            )}

            {/* Table-Only Diff View with directional slide transition */}
            <div
              key={activeEntry.sheetName}
              className={cn(
                'flex min-h-0 flex-1 flex-col transition-opacity',
                sheetSlideDir === 'right' && 'sheet-slide-right',
                sheetSlideDir === 'left' && 'sheet-slide-left',
                isSheetDimmed && 'opacity-40'
              )}
            >
              <DiffTable
                ref={diffTableRef}
                sheetName={activeEntry.sheetName}
                schemaRowId={activeDiff.schemaRowId}
                svnResolvers={svnResolvers}
                idColumnHeader={activeDiff.idColumnHeader}
                idHeaderDiff={activeDiff.idHeaderDiff}
                onlyUnresolved={onlyUnresolved}
                onChooseIdHeader={(choice) =>
                  updateActiveSheetDecisions((prev) => ({ ...prev, idHeaderChoice: choice }))
                }
                sheetPresence={activeEntry.presence}
                visibleColumns={visibleColumns}
                hiddenComments={hiddenComments}
                onToggleComment={toggleComment}
                rows={filteredRows}
                decisions={activeDecisions}
                focusedTargetId={focusedTargetId}
                zoom={tableZoom}
                zoomAnchorRef={zoomAnchorRef}
                onChooseCell={handleChooseCell}
                onChooseCellComment={handleChooseCellComment}
                onToggleRowInclude={handleToggleRowInclude}
                onToggleColumnInclude={handleToggleColumnInclude}
                onChooseHeaderName={handleChooseHeaderName}
                onChooseHeaderComment={handleChooseHeaderComment}
                onResetFilters={() => {
                  setActiveFilter('all');
                  setSearchQuery('');
                  setOnlyUnresolved(false);
                }}
              />
            </div>

            {/* Excel-style Bottom Multi-Sheet Tab Bar & Zoom Controls */}
            <SheetTabBar
              wbDiff={wbDiff}
              activeSheetName={activeEntry.sheetName}
              summaries={workbookMetrics.tabSummaries}
              onlyChangedSheets={onlyChangedSheets}
              onToggleOnlyChangedSheets={() => setOnlyChangedSheets((v) => !v)}
              onSelectSheet={handleSelectSheet}
              onResetActiveSheet={handleResetActiveSheet}
              tableZoom={tableZoom}
              minZoom={MIN_TABLE_ZOOM}
              maxZoom={MAX_TABLE_ZOOM}
              onZoomIn={handleZoomIn}
              onZoomOut={handleZoomOut}
              onResetZoom={handleResetZoom}
            />
          </>
        )}
      </main>

      {/* Ctrl+F Centered Floating Search Bar */}
      {floatingSearchOpen && wbDiff && (
        <div
          className="fixed inset-0 z-50 bg-black/25 backdrop-blur-[1px]"
          onClick={() => setFloatingSearchOpen(false)}
        >
          <div
            onClick={(e) => e.stopPropagation()}
            className="fixed top-20 left-1/2 flex w-[min(92vw,520px)] -translate-x-1/2 items-center gap-2.5 rounded-xl border border-border bg-popover px-3.5 py-2.5 shadow-2xl"
          >
            <Search className="size-4 shrink-0 text-muted-foreground" />
            <input
              ref={floatingSearchInputRef}
              type="text"
              value={searchQuery}
              onChange={(e) => setSearchQuery(e.target.value)}
              onKeyDown={(e) => {
                if (e.key === 'Enter' || e.key === 'Escape') {
                  e.preventDefault();
                  setFloatingSearchOpen(false);
                }
              }}
              placeholder={`在「${activeSheetKey}」中搜索 ID 或单元格内容...`}
              className="w-full bg-transparent text-sm font-medium text-foreground outline-none placeholder:text-muted-foreground"
            />
            <span className="shrink-0 text-xs font-medium text-muted-foreground tabular-nums">
              {filteredRows.length} 行
            </span>
            {searchQuery && (
              <Button
                variant="ghost"
                size="icon-xs"
                title="清空搜索"
                onClick={() => {
                  setSearchQuery('');
                  floatingSearchInputRef.current?.focus();
                }}
              >
                <X className="size-3.5" />
              </Button>
            )}
            <kbd className="rounded border border-border bg-muted px-1.5 py-0.5 text-[11px] text-muted-foreground">
              Esc
            </kbd>
          </div>
        </div>
      )}

      {wbDiff && (
        <ExportModal
          key={makeDefaultExportName(wbA)}
          open={exportModalOpen}
          pendingTotal={pendingTotalItems}
          sheetItems={workbookMetrics.exportItems}
          defaultFileName={makeDefaultExportName(wbA)}
          includedSheetCount={workbookMetrics.includedSheetCount}
          onJumpToSheet={(name) => {
            setExportModalOpen(false);
            handleSelectSheet(name);
          }}
          onClose={() => setExportModalOpen(false)}
          onConfirmExport={handleConfirmExport}
        />
      )}

      <SvnHoverTooltip hover={sheetSvnHover} />

      <UpdateProgressDialog
        open={updateDialogOpen}
        updateInfo={updateInfo}
        updateStatus={updateStatus}
        onClose={() => setUpdateDialogOpen(false)}
        onRetry={handleStartOrShowUpdate}
        onOpenReleasePage={(url) => void nativeOpenUrl(url)}
      />

      <Dialog
        open={!!problem}
        onOpenChange={(open) => {
          if (!open) setProblem('');
        }}
      >
        <DialogContent
          title="无法完成操作"
          onClose={() => setProblem('')}
          footer={<Button onClick={() => setProblem('')}>知道了</Button>}
        >
          <div className="max-h-[55vh] overflow-auto whitespace-pre-wrap break-words select-text text-sm leading-relaxed">
            {problem}
          </div>
        </DialogContent>
      </Dialog>
      {toast && (
        <div
          role="status"
          className="fixed right-5 bottom-14 z-50 flex max-w-[440px] items-center gap-2.5 rounded-lg border border-border bg-popover px-3.5 py-2.5 text-[13px] text-popover-foreground shadow-xl"
        >
          {toast.type === 'success' ? (
            <CheckCircle2 className="size-4 shrink-0 text-[var(--diff-add)]" />
          ) : (
            <AlertCircle className="size-4 shrink-0 text-destructive" />
          )}
          <span className="truncate font-medium">{toast.message}</span>
          {toast.savedPath && (
            <div className="ml-1 flex items-center gap-1">
              <Button
                variant="outline"
                size="xs"
                onClick={() => void nativeOpenPath(toast.savedPath!)}
              >
                <ExternalLink className="size-3" />
                打开
              </Button>
              <Button
                variant="outline"
                size="xs"
                onClick={() => void nativeRevealInExplorer(toast.savedPath!)}
              >
                <FolderOpen className="size-3" />
                位置
              </Button>
            </div>
          )}
        </div>
      )}
    </div>
  );
}

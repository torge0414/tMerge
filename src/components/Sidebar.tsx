import React, { useRef, useState } from 'react';
import { Check, ChevronDown, ChevronUp, Download, FolderOpen, Moon, Sun, Trash2 } from 'lucide-react';
import { cn } from '../lib/utils';
import { Button } from './ui/button';
import { SideBadge } from './ui/side-badge';
import type { DiffResult, ParsedWorkbook, SidebarFilter, WorkbookDiffResult } from '../types';

interface SidebarProps {
  collapsed: boolean;
  theme: 'dark' | 'light';
  onToggleTheme: () => void;
  wbA: ParsedWorkbook | null;
  wbB: ParsedWorkbook | null;
  wbDiff: WorkbookDiffResult | null;
  activeSheetName: string;
  activeDiff: DiffResult | null;
  activeFilter: SidebarFilter;
  onSelectFilter: (filter: SidebarFilter) => void;
  canIncludeAllA: boolean;
  canIncludeAllB: boolean;
  onIncludeAllSide: (side: 'A' | 'B') => void;
  onFileSelected: (slot: 'A' | 'B', file: File) => void;
  onPickFileClick: (slot: 'A' | 'B', fallbackInput: HTMLInputElement | null) => void;
  onClearSlot: (slot: 'A' | 'B') => void;
  totalResolvedDiffCells: number;
  totalDiffCells: number;
  pendingTotalItems: number;
  completedSheetCount: number;
  onJumpPending: (direction: 1 | -1) => void;
  canExport: boolean;
  onOpenExport: () => void;
}

export const Sidebar: React.FC<SidebarProps> = ({
  collapsed,
  theme,
  onToggleTheme,
  wbA,
  wbB,
  wbDiff,
  activeSheetName,
  activeDiff,
  activeFilter,
  onSelectFilter,
  canIncludeAllA,
  canIncludeAllB,
  onIncludeAllSide,
  onFileSelected,
  onPickFileClick,
  onClearSlot,
  totalResolvedDiffCells,
  totalDiffCells,
  pendingTotalItems,
  completedSheetCount,
  onJumpPending,
  canExport,
  onOpenExport,
}) => {
  const inputARef = useRef<HTMLInputElement>(null);
  const inputBRef = useRef<HTMLInputElement>(null);
  const [dragSlot, setDragSlot] = useState<'A' | 'B' | null>(null);

  const handleDrop = (slot: 'A' | 'B') => (e: React.DragEvent) => {
    e.preventDefault();
    e.stopPropagation();
    setDragSlot(null);
    const file = e.dataTransfer.files?.[0];
    if (file) onFileSelected(slot, file);
  };

  const renderSlot = (slot: 'A' | 'B', wb: ParsedWorkbook | null) => {
    const isA = slot === 'A';
    const inputRef = isA ? inputARef : inputBRef;
    const hasActiveSheet = Boolean(
      wb && activeSheetName && wb.sheetNames.includes(activeSheetName)
    );

    return (
      <div
        onDragOver={(e) => {
          e.preventDefault();
          setDragSlot(slot);
        }}
        onDragLeave={() => setDragSlot((prev) => (prev === slot ? null : prev))}
        onDrop={handleDrop(slot)}
        className={cn(
          'rounded-lg border border-sidebar-border bg-card/70 p-3 transition-colors',
          dragSlot === slot &&
            (isA
              ? 'border-[var(--diff-a)] bg-[var(--diff-a-bg)]'
              : 'border-[var(--diff-b)] bg-[var(--diff-b-bg)]')
        )}
      >
        <input
          ref={inputRef}
          type="file"
          accept=".xlsx,.xls,.csv"
          className="hidden"
          onChange={(e) => {
            const file = e.target.files?.[0];
            if (file) onFileSelected(slot, file);
            e.target.value = '';
          }}
        />
        <div className="mb-1.5 flex items-center justify-between">
          <span className="inline-flex items-center gap-1.5 text-[13px] font-semibold text-foreground">
            <SideBadge side={slot} />
            <span>表</span>
          </span>
          <div className="flex items-center gap-0.5">
            <Button
              variant="ghost"
              size="icon-xs"
              title="替换"
              onClick={() => onPickFileClick(slot, inputRef.current)}
            >
              <FolderOpen className="size-3.5" />
            </Button>
            {wb && (
              <Button variant="ghost" size="icon-xs" title="移除" onClick={() => onClearSlot(slot)}>
                <Trash2 className="size-3.5" />
              </Button>
            )}
          </div>
        </div>

        {wb && (
          <>
            <div
              className="truncate text-[13.5px] font-semibold text-foreground"
              title={wb.fileName}
            >
              {wb.fileName}
            </div>
            <div className="mt-1.5 flex items-center justify-between gap-2 text-xs font-medium text-muted-foreground">
              <span>{wb.sheetNames.length} 页</span>
              {activeSheetName && (
                <span
                  className={cn(
                    'truncate',
                    hasActiveSheet ? 'text-foreground/90' : 'text-muted-foreground/65'
                  )}
                  title={hasActiveSheet ? activeSheetName : '无此页签'}
                >
                  {hasActiveSheet ? activeSheetName : '无此页'}
                </span>
              )}
            </div>
          </>
        )}
      </div>
    );
  };

  const totalDiffRows = activeDiff
    ? (activeDiff.idHeaderDiff ? 1 : 0) +
      activeDiff.stats.headerNameDiffs +
      activeDiff.stats.headerCommentDiffs +
      activeDiff.stats.onlyACols +
      activeDiff.stats.addedBCols +
      activeDiff.stats.conflictRows +
      activeDiff.stats.addedBRows +
      activeDiff.stats.onlyARows
    : 0;

  const navItems: {
    id: SidebarFilter;
    label: string;
    dotColor: string;
    count: number;
  }[] = [
    { id: 'all-diffs', label: '差异', dotColor: 'var(--diff-warn)', count: totalDiffRows },
    {
      id: 'only-a',
      label: '仅 A',
      dotColor: 'var(--diff-a)',
      count: activeDiff?.stats.onlyARows ?? 0,
    },
    {
      id: 'added-b',
      label: '仅 B',
      dotColor: 'var(--diff-b)',
      count: activeDiff?.stats.addedBRows ?? 0,
    },
    {
      id: 'all',
      label: '全部',
      dotColor: 'var(--muted-foreground)',
      count: activeDiff?.stats.totalRows ?? 0,
    },
  ];

  const pct =
    totalDiffCells === 0
      ? pendingTotalItems === 0
        ? 100
        : 50
      : Math.round((totalResolvedDiffCells / totalDiffCells) * 100);

  return (
    <aside
      className={cn(
        'flex h-full shrink-0 flex-col bg-sidebar text-sidebar-foreground transition-[width,opacity] duration-200 select-none overflow-hidden',
        collapsed ? 'w-0 opacity-0 pointer-events-none' : 'w-[252px] opacity-100'
      )}
    >
      {/* Scrollable Rail Body */}
      <div className="flex flex-1 flex-col gap-5 overflow-y-auto px-3 pt-2.5 pb-2">
        <section>
          <div className="mb-2 flex items-center justify-between px-1.5">
            <span className="text-xs font-semibold tracking-wider text-muted-foreground uppercase">
              文件
            </span>
            <Button
              variant="ghost"
              size="icon-xs"
              title={theme === 'dark' ? '切换浅色主题' : '切换深色主题'}
              onClick={onToggleTheme}
            >
              {theme === 'dark' ? <Sun className="size-4" /> : <Moon className="size-4" />}
            </Button>
          </div>
          <div className="flex flex-col gap-2.5">
            {renderSlot('A', wbA)}
            {renderSlot('B', wbB)}
          </div>
        </section>

        <section>
          <div className="mb-2 px-1.5 text-xs font-semibold tracking-wider text-muted-foreground uppercase">
            筛选
          </div>
          <nav className="flex flex-col gap-1" aria-label="差异筛选">
            {navItems.map((item) => {
              const isActive = activeFilter === item.id;
              const quickSide: 'A' | 'B' | null =
                item.id === 'only-a' ? 'A' : item.id === 'added-b' ? 'B' : null;
              const hasSideItems =
                quickSide === 'A'
                  ? Boolean(
                      activeDiff &&
                        (activeDiff.stats.onlyARows > 0 || activeDiff.stats.onlyACols > 0)
                    )
                  : quickSide === 'B'
                    ? Boolean(
                        activeDiff &&
                          (activeDiff.stats.addedBRows > 0 || activeDiff.stats.addedBCols > 0)
                      )
                    : false;
              const canApprove = quickSide === 'A' ? canIncludeAllA : canIncludeAllB;

              return (
                <div key={item.id} className="group flex items-center">
                  <button
                    type="button"
                    disabled={!activeDiff}
                    onClick={() => onSelectFilter(item.id)}
                    className={cn(
                      'flex h-9 min-w-0 flex-1 cursor-pointer items-center justify-between rounded-md px-2.5 text-[13.5px] font-medium transition-colors outline-none disabled:pointer-events-none disabled:opacity-40',
                      isActive
                        ? 'bg-sidebar-accent font-semibold text-sidebar-accent-foreground'
                        : 'text-muted-foreground hover:bg-sidebar-accent/60 hover:text-foreground'
                    )}
                  >
                    <span className="inline-flex items-center gap-2.5">
                      <span className="size-2 rounded-full" style={{ background: item.dotColor }} />
                      <span>{item.label}</span>
                    </span>
                    <span className="text-xs font-semibold tabular-nums">
                      {activeDiff ? item.count : '—'}
                    </span>
                  </button>

                  {quickSide && hasSideItems && (
                    <div className="w-0 shrink-0 overflow-hidden opacity-0 transition-[width,margin,opacity] duration-150 group-hover:ml-1.5 group-hover:w-8 group-hover:opacity-100 group-focus-within:ml-1.5 group-focus-within:w-8 group-focus-within:opacity-100">
                      <button
                        type="button"
                        disabled={!canApprove}
                        aria-label={`一键保留仅 ${quickSide}`}
                        title={
                          canApprove
                            ? `一键保留仅 ${quickSide}`
                            : `仅 ${quickSide} 已全部保留`
                        }
                        onClick={() => onIncludeAllSide(quickSide)}
                        className={cn(
                          'flex size-8 cursor-pointer items-center justify-center rounded-md border transition-colors outline-none disabled:cursor-default disabled:opacity-35',
                          quickSide === 'A'
                            ? 'border-[var(--diff-a-border)] bg-[var(--diff-a-bg)] text-[var(--diff-a)] hover:bg-[var(--diff-a)] hover:text-white dark:hover:text-zinc-950'
                            : 'border-[var(--diff-b-border)] bg-[var(--diff-b-bg)] text-[var(--diff-b)] hover:bg-[var(--diff-b)] hover:text-white dark:hover:text-zinc-950'
                        )}
                      >
                        <Check className="size-4" strokeWidth={2.5} />
                      </button>
                    </div>
                  )}
                </div>
              );
            })}
          </nav>
        </section>
      </div>

      {/* Bottom Progress & Actions Card */}
      {wbDiff && (
        <div className="mx-3 mb-2.5 flex flex-col gap-2.5 rounded-lg border border-sidebar-border bg-card/70 p-3">
          <div>
            <div className="mb-2 text-[13px] font-medium text-muted-foreground">进度</div>
            <div className="h-1 w-full overflow-hidden rounded-full bg-muted">
              <div
                className="h-full rounded-full transition-all duration-300"
                style={{
                  width: `${pendingTotalItems === 0 ? 100 : pct}%`,
                  background: pendingTotalItems === 0 ? 'var(--diff-add)' : 'var(--foreground)',
                }}
              />
            </div>
            <div className="mt-2 flex items-center justify-between text-xs font-medium text-muted-foreground">
              <span>
                {totalResolvedDiffCells}/{totalDiffCells}
              </span>
              <span>
                {completedSheetCount}/{wbDiff.stats.totalSheets} 页
              </span>
            </div>
          </div>

          <div className="grid grid-cols-2 gap-1.5">
            <Button
              variant="outline"
              size="sm"
              className="w-full"
              disabled={pendingTotalItems === 0}
              title="上一项 (Alt+↑)"
              onClick={() => onJumpPending(-1)}
            >
              <ChevronUp className="size-3.5" />
              上一项
            </Button>
            <Button
              variant="outline"
              size="sm"
              className="w-full"
              disabled={pendingTotalItems === 0}
              title="下一项 (F8 / Alt+↓)"
              onClick={() => onJumpPending(1)}
            >
              下一项
              <ChevronDown className="size-3.5" />
            </Button>
          </div>

          <Button
            variant="default"
            size="sm"
            className="w-full"
            disabled={!canExport}
            title={
              canExport
                ? '导出 Excel'
                : pendingTotalItems
                  ? '请先完成所有决断'
                  : '请至少保留一个页签'
            }
            onClick={onOpenExport}
          >
            <Download className="size-3.5" />
            导出 Excel
          </Button>
        </div>
      )}
    </aside>
  );
};

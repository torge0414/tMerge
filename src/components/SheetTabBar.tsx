import React, { useLayoutEffect, useRef, useState } from 'react';
import { Check, Filter, Minus, Plus, RotateCcw } from 'lucide-react';
import { cn } from '../lib/utils';
import { ExclusiveSheetBadge } from './Inclusion';
import { Badge } from './ui/badge';
import { Button } from './ui/button';
import type { SheetDecision, WorkbookDiffResult } from '../types';

export interface SheetTabSummary {
  sheetName: string;
  unresolvedCount: number;
  pendingAdditions: { A: number; B: number };
  decision: SheetDecision;
}

interface SheetTabBarProps {
  wbDiff: WorkbookDiffResult;
  activeSheetName: string;
  summaries: Record<string, SheetTabSummary>;
  onlyChangedSheets: boolean;
  onToggleOnlyChangedSheets: () => void;
  onSelectSheet: (sheetName: string) => void;
  onResetActiveSheet: () => void;
  tableZoom: number;
  minZoom: number;
  maxZoom: number;
  onZoomIn: () => void;
  onZoomOut: () => void;
  onResetZoom: () => void;
}

export const SheetTabBar: React.FC<SheetTabBarProps> = ({
  wbDiff,
  activeSheetName,
  summaries,
  onlyChangedSheets,
  onToggleOnlyChangedSheets,
  onSelectSheet,
  onResetActiveSheet,
  tableZoom,
  minZoom,
  maxZoom,
  onZoomIn,
  onZoomOut,
  onResetZoom,
}) => {
  const scrollRef = useRef<HTMLDivElement>(null);
  const tabRefs = useRef<Map<string, HTMLDivElement>>(new Map());
  const [indicator, setIndicator] = useState<{ left: number; width: number; ready: boolean }>({
    left: 0,
    width: 0,
    ready: false,
  });

  const visibleNames = onlyChangedSheets
    ? wbDiff.sheetNames.filter((name) => wbDiff.sheets[name].hasChanges)
    : wbDiff.sheetNames;

  const displayNames = visibleNames.length > 0 ? visibleNames : wbDiff.sheetNames;
  const hasIdenticalSheets = wbDiff.stats.totalSheets > wbDiff.stats.changedSheets;

  useLayoutEffect(() => {
    const activeEl = tabRefs.current.get(activeSheetName);
    if (!activeEl) return;

    const updateIndicator = () => {
      setIndicator({
        left: activeEl.offsetLeft,
        width: activeEl.offsetWidth,
        ready: true,
      });
    };

    updateIndicator();

    // Ensure active tab is scrolled into view horizontally
    activeEl.scrollIntoView({
      behavior: 'smooth',
      block: 'nearest',
      inline: 'nearest',
    });

    const observer = new ResizeObserver(updateIndicator);
    observer.observe(activeEl);
    return () => observer.disconnect();
  }, [activeSheetName, displayNames.length, summaries]);

  const zoomPct = Math.round(tableZoom * 100);

  return (
    <div
      className="flex h-10 shrink-0 items-stretch justify-between gap-2 border-t border-border bg-card/50 px-3"
      role="tablist"
      aria-label="工作表页签"
    >
      <div
        ref={scrollRef}
        onWheel={(e) => {
          if (e.ctrlKey || e.metaKey) return;
          const el = scrollRef.current;
          if (!el || el.scrollWidth <= el.clientWidth) return;
          if (Math.abs(e.deltaY) > Math.abs(e.deltaX)) {
            e.preventDefault();
            el.scrollLeft += e.deltaY;
          }
        }}
        className="relative flex min-w-0 flex-1 items-stretch gap-0.5 overflow-x-auto [scrollbar-width:none] [&::-webkit-scrollbar]:hidden"
      >
        {displayNames.map((name) => {
          const entry = wbDiff.sheets[name];
          const summary = summaries[name];
          const isActive = name === activeSheetName;
          const decision = summary?.decision ?? 'include';
          const unresolved = summary?.unresolvedCount ?? 0;
          const { A, B } = summary?.pendingAdditions ?? { A: 0, B: 0 };
          const differences = unresolved - A - B;

          return (
            <div
              key={name}
              ref={(el) => {
                if (el) tabRefs.current.set(name, el);
                else tabRefs.current.delete(name);
              }}
              role="tab"
              aria-selected={isActive}
              tabIndex={0}
              onClick={() => onSelectSheet(name)}
              onKeyDown={(e) => {
                if (e.key === 'Enter' || e.key === ' ') {
                  e.preventDefault();
                  onSelectSheet(name);
                }
              }}
              className={cn(
                'relative inline-flex shrink-0 cursor-pointer items-center gap-2 px-3.5 text-[13.5px] font-medium whitespace-nowrap transition-colors outline-none select-none',
                isActive
                  ? 'bg-background text-foreground font-semibold'
                  : 'text-muted-foreground hover:bg-accent/60 hover:text-foreground',
                decision === 'exclude' && 'opacity-55'
              )}
            >
              <span className={cn(decision === 'exclude' && 'line-through')}>{name}</span>

              {entry.presence !== 'both' ? (
                <ExclusiveSheetBadge presence={entry.presence} decision={decision} />
              ) : unresolved > 0 ? (
                <span className="inline-flex items-center gap-1">
                  {differences > 0 && (
                    <Badge variant="warning" title="差异">
                      {differences}
                    </Badge>
                  )}
                  {A > 0 && (
                    <Badge variant="info" title="仅 A 新增">
                      {A}
                    </Badge>
                  )}
                  {B > 0 && (
                    <Badge variant="purple" title="仅 B 新增">
                      {B}
                    </Badge>
                  )}
                </span>
              ) : entry.hasChanges ? (
                <Check className="size-3.5 text-[var(--diff-add)]" strokeWidth={2.5} />
              ) : null}

              {isActive && (
                <button
                  type="button"
                  title="重置本页决断"
                  aria-label={`重置「${name}」本页决断`}
                  onClick={(e) => {
                    e.stopPropagation();
                    onResetActiveSheet();
                  }}
                  className="ml-0.5 inline-flex size-5.5 cursor-pointer items-center justify-center rounded-md text-muted-foreground transition-colors hover:bg-accent hover:text-foreground"
                >
                  <RotateCcw className="size-3.5" />
                </button>
              )}
            </div>
          );
        })}

        {/* Smooth Sliding Active Tab Bottom Underline */}
        {indicator.ready && (
          <span
            aria-hidden="true"
            className="pointer-events-none absolute bottom-0 left-0 h-[2px] rounded-full bg-foreground transition-[transform,width] duration-250 ease-[cubic-bezier(0.22,1,0.36,1)]"
            style={{
              width: `${indicator.width}px`,
              transform: `translateX(${indicator.left}px)`,
            }}
          />
        )}
      </div>

      <div className="flex shrink-0 items-center gap-2">
        {hasIdenticalSheets && (
          <Button
            variant={onlyChangedSheets ? 'secondary' : 'ghost'}
            size="xs"
            onClick={onToggleOnlyChangedSheets}
            title="仅显示有变更的页签"
          >
            <Filter className="size-3.5" />
            仅变更 {wbDiff.stats.changedSheets}/{wbDiff.stats.totalSheets}
          </Button>
        )}

        {hasIdenticalSheets && <span className="h-4 w-px bg-border" aria-hidden="true" />}

        {/* Excel-style bottom-right zoom controls */}
        <div className="flex items-center gap-0.5" role="group" aria-label="表格缩放">
          <Button
            variant="ghost"
            size="icon-xs"
            disabled={tableZoom <= minZoom}
            onClick={onZoomOut}
            title="缩小表格 (Ctrl + 滚轮向下 / Ctrl + -)"
            aria-label="缩小表格"
          >
            <Minus className="size-3.5" />
          </Button>
          <button
            type="button"
            onClick={onResetZoom}
            title="点击重置为 100% (Ctrl + 0)"
            className={cn(
              'h-6 min-w-[44px] cursor-pointer rounded px-1.5 text-center text-xs font-medium tabular-nums transition-colors hover:bg-accent hover:text-foreground',
              zoomPct === 100 ? 'text-muted-foreground' : 'font-semibold text-foreground'
            )}
          >
            {zoomPct}%
          </button>
          <Button
            variant="ghost"
            size="icon-xs"
            disabled={tableZoom >= maxZoom}
            onClick={onZoomIn}
            title="放大表格 (Ctrl + 滚轮向上 / Ctrl + +)"
            aria-label="放大表格"
          >
            <Plus className="size-3.5" />
          </Button>
        </div>
      </div>
    </div>
  );
};

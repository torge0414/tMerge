import React, { useLayoutEffect, useRef, useState } from 'react';
import { createPortal } from 'react-dom';
import { GitCommitHorizontal, Loader2 } from 'lucide-react';
import { formatSvnDate } from '../lib/svnBlame';
import { SideBadge } from './ui/side-badge';
import type { CellChoice, SvnBlameResult } from '../types';

export interface SvnHoverState {
  side: CellChoice;
  rect: DOMRect;
  loading: boolean;
  result?: SvnBlameResult;
}

interface SvnHoverTooltipProps {
  hover: SvnHoverState | null;
}

const VIEWPORT_PAD = 10;
const GAP = 8;

export const SvnHoverTooltip: React.FC<SvnHoverTooltipProps> = ({ hover }) => {
  const boxRef = useRef<HTMLDivElement>(null);
  const [pos, setPos] = useState<{ left: number; top: number; ready: boolean }>({
    left: 0,
    top: 0,
    ready: false,
  });

  useLayoutEffect(() => {
    if (!hover || !boxRef.current) return;
    const box = boxRef.current.getBoundingClientRect();
    const vw = window.innerWidth;
    const vh = window.innerHeight;

    let left = hover.rect.left;
    if (left + box.width > vw - VIEWPORT_PAD) {
      left = Math.max(VIEWPORT_PAD, vw - VIEWPORT_PAD - box.width);
    }
    if (left < VIEWPORT_PAD) left = VIEWPORT_PAD;

    // Prefer above the hovered option; flip below if not enough space above
    let top = hover.rect.top - box.height - GAP;
    if (top < VIEWPORT_PAD) {
      top = Math.min(vh - VIEWPORT_PAD - box.height, hover.rect.bottom + GAP);
    }
    if (top < VIEWPORT_PAD) top = VIEWPORT_PAD;

    setPos({ left: Math.round(left), top: Math.round(top), ready: true });
  }, [hover]);

  if (!hover) return null;

  const { side, loading, result } = hover;

  return createPortal(
    <div
      ref={boxRef}
      role="tooltip"
      style={{
        left: pos.left,
        top: pos.top,
        opacity: pos.ready ? 1 : 0,
      }}
      className="pointer-events-none fixed z-60 w-max max-w-[360px] rounded-lg border border-border bg-popover px-3 py-2.5 text-xs text-popover-foreground shadow-xl transition-opacity duration-100"
    >
      {loading || !result ? (
        <div className="flex items-center gap-2 text-muted-foreground">
          <SideBadge side={side} size="sm" />
          <Loader2 className="size-3.5 animate-spin" />
          <span>查询 SVN 提交信息…</span>
        </div>
      ) : result.status === 'found' ? (
        <div className="flex flex-col gap-1.5">
          <div className="flex items-center gap-1.5">
            <SideBadge side={side} size="sm" />
            <GitCommitHorizontal className="size-3.5 shrink-0 text-muted-foreground" />
            <span className="font-semibold tabular-nums text-foreground">
              r{result.commit.revision}
            </span>
            {result.commit.author && (
              <span className="font-medium text-foreground/90">{result.commit.author}</span>
            )}
            {result.commit.date && (
              <span className="ml-auto pl-2 tabular-nums text-muted-foreground">
                {formatSvnDate(result.commit.date)}
              </span>
            )}
          </div>
          <div className="max-h-[160px] overflow-hidden whitespace-pre-wrap break-words leading-[1.45] text-foreground/90 [overflow-wrap:anywhere]">
            {result.commit.message ? (
              result.commit.message
            ) : (
              <span className="italic text-muted-foreground">(无提交说明)</span>
            )}
          </div>
        </div>
      ) : result.status === 'uncommitted' ? (
        <div className="flex flex-col gap-1">
          <div className="flex items-center gap-1.5">
            <SideBadge side={side} size="sm" />
            <span className="font-semibold text-[var(--diff-warn-ink)]">本地未提交修改</span>
          </div>
          {result.baseCommit && (
            <div className="text-muted-foreground">
              基于 r{result.baseCommit.revision}
              {result.baseCommit.author ? ` · ${result.baseCommit.author}` : ''}
              {result.baseCommit.date ? ` · ${formatSvnDate(result.baseCommit.date)}` : ''}
            </div>
          )}
        </div>
      ) : result.status === 'older-than-limit' ? (
        <div className="flex flex-col gap-1">
          <div className="flex items-center gap-1.5">
            <SideBadge side={side} size="sm" />
            <span className="font-medium text-foreground">
              早于最近 {result.limit} 条提交
            </span>
          </div>
          <div className="text-muted-foreground">
            最早检查至 r{result.oldestChecked.revision}
            {result.oldestChecked.date ? `（${formatSvnDate(result.oldestChecked.date)}）` : ''}
          </div>
        </div>
      ) : (
        <div className="flex items-center gap-1.5 text-muted-foreground">
          <SideBadge side={side} size="sm" />
          <span className="break-words [overflow-wrap:anywhere]">
            SVN 查询失败：{result.message}
          </span>
        </div>
      )}
    </div>,
    document.body
  );
};

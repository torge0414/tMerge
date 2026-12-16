import React, {
  useCallback,
  useEffect,
  useImperativeHandle,
  useLayoutEffect,
  useMemo,
  useRef,
  useState,
} from 'react';
import { InclusionButtons } from './Inclusion';
import { TableRows, WINDOW_THRESHOLD, type RowWindow } from './WindowedRows';
import { Check, ChevronDown, ChevronRight, FilterX, MessageSquareText } from 'lucide-react';
import { dict, makeCellKey } from '../lib/excelEngine';
import type { SvnBlameResolver } from '../lib/svnBlame';
import { cn } from '../lib/utils';
import { SvnHoverTooltip, type SvnHoverState } from './SvnHoverTooltip';
import { Badge } from './ui/badge';
import { Button } from './ui/button';
import { SideBadge } from './ui/side-badge';
import type {
  CellChoice,
  ColumnMeta,
  CommentDiff,
  DiffRow,
  MergeDecisions,
  SheetPresence,
  SvnBlameTarget,
} from '../types';

import {
  ID_HEADER_TARGET,
  makeCellTargetId,
  makeCellCommentTargetId,
  makeRowTargetId,
  makeColumnTargetId,
  makeHeaderNameTargetId,
  makeHeaderCommentTargetId,
} from '../lib/review';
export interface DiffTableHandle {
  scrollToTarget: (targetId: string, kind: 'cell' | 'row' | 'header', rowId?: string) => void;
}

interface DiffTableProps {
  sheetName: string;
  schemaRowId?: string;
  svnResolvers?: { A: SvnBlameResolver | null; B: SvnBlameResolver | null };
  idColumnHeader: string;
  idHeaderDiff?: { A: string; B: string };
  onChooseIdHeader: (choice: CellChoice) => void;
  onlyUnresolved: boolean;
  sheetPresence: SheetPresence;
  visibleColumns: ColumnMeta[];
  hiddenComments: ReadonlySet<string>;
  onToggleComment: (key: string) => void;
  rows: DiffRow[];
  decisions: MergeDecisions;
  focusedTargetId: string | null;
  zoom: number;
  zoomAnchorRef?: React.MutableRefObject<{ clientX: number; clientY: number } | null>;
  onChooseCell: (rowId: string, colKey: string, choice: CellChoice) => void;
  onChooseCellComment: (rowId: string, colKey: string, choice: CellChoice) => void;
  onToggleRowInclude: (rowId: string, include: boolean) => void;
  onToggleColumnInclude: (colKey: string, include: boolean) => void;
  onChooseHeaderName: (colKey: string, choice: CellChoice) => void;
  onChooseHeaderComment: (colKey: string, choice: CellChoice) => void;
  onResetFilters: () => void;
}

function estimateVisualLen(text: string): number {
  let len = 0;
  for (const ch of text) {
    len += ch.charCodeAt(0) > 255 ? 2 : 1;
    if (len > 26) break;
  }
  return len;
}

export const DiffTable = React.forwardRef<DiffTableHandle, DiffTableProps>(
  (
    {
      sheetName,
      schemaRowId,
      svnResolvers,
      idColumnHeader,
      idHeaderDiff,
      onChooseIdHeader,
      onlyUnresolved,
      sheetPresence,
      visibleColumns,
      hiddenComments,
      onToggleComment,
      rows,
      decisions,
      focusedTargetId,
      zoom,
      zoomAnchorRef,
      onChooseCell,
      onChooseCellComment,
      onToggleRowInclude,
      onToggleColumnInclude,
      onChooseHeaderName,
      onChooseHeaderComment,
      onResetFilters,
    },
    ref
  ) => {
    const windowRef = useRef<RowWindow>(null);
    const scrollContainerRef = useRef<HTMLDivElement>(null);
    const theadRef = useRef<HTMLTableSectionElement>(null);
    const stickyHeaderCellRef = useRef<HTMLTableCellElement>(null);
    const targetElementsRef = useRef<Map<string, HTMLElement>>(new Map());
    const prevZoomRef = useRef<number>(zoom);
    const [svnHover, setSvnHover] = useState<SvnHoverState | null>(null);
    const hoverTimerRef = useRef<number | null>(null);
    const hoverTokenRef = useRef(0);

    const clearSvnHover = useCallback(() => {
      hoverTokenRef.current += 1;
      if (hoverTimerRef.current !== null) {
        window.clearTimeout(hoverTimerRef.current);
        hoverTimerRef.current = null;
      }
      setSvnHover(null);
    }, []);

    useEffect(() => {
      clearSvnHover();
    }, [sheetName, svnResolvers, clearSvnHover]);

    useEffect(() => {
      const container = scrollContainerRef.current;
      if (!container) return;
      container.addEventListener('scroll', clearSvnHover, { passive: true });
      return () => container.removeEventListener('scroll', clearSvnHover);
    }, [clearSvnHover]);

    useEffect(() => clearSvnHover, [clearSvnHover]);

    const handleOptionHoverEnter = useCallback(
      (side: CellChoice, target: SvnBlameTarget, el: HTMLElement) => {
        const resolver = svnResolvers?.[side];
        // If this side's file is NOT in an SVN working copy, provide zero hover feedback.
        if (!resolver || !resolver.available) return;

        if (hoverTimerRef.current !== null) {
          window.clearTimeout(hoverTimerRef.current);
          hoverTimerRef.current = null;
        }
        const token = ++hoverTokenRef.current;
        const cached = resolver.getCached(target);
        const delay = cached ? 60 : 120;

        hoverTimerRef.current = window.setTimeout(() => {
          hoverTimerRef.current = null;
          if (hoverTokenRef.current !== token || !el.isConnected) return;
          const rect = el.getBoundingClientRect();
          const hit = resolver.getCached(target);
          if (hit) {
            setSvnHover({ side, rect, loading: false, result: hit });
            return;
          }
          setSvnHover({ side, rect, loading: true });
          void resolver.resolve(target).then((result) => {
            if (hoverTokenRef.current !== token || !el.isConnected) return;
            setSvnHover({ side, rect: el.getBoundingClientRect(), loading: false, result });
          });
        }, delay);
      },
      [svnResolvers]
    );

    const makeSvnTarget = useCallback(
      (
        kind: 'cell' | 'cell-comment' | 'header-name' | 'header-comment' | 'column',
        col: ColumnMeta,
        side: CellChoice,
        rowId?: string
      ): SvnBlameTarget => {
        const sourceColKey = (side === 'A' ? col.sourceKeyA : col.sourceKeyB) ?? col.key;
        if (kind === 'cell' || kind === 'cell-comment') {
          return {
            kind,
            sheetName,
            rowId: rowId!,
            colKey: col.key,
            sourceColKey,
            isIdCol: col.isIdCol,
            schemaRowId,
            schemaFieldId: col.schemaFieldId,
          };
        }
        return {
          kind,
          sheetName,
          colKey: col.key,
          sourceColKey,
          isIdCol: col.isIdCol,
          schemaRowId,
          schemaFieldId: col.schemaFieldId,
        };
      },
      [sheetName, schemaRowId]
    );

    const idColumnMeta = visibleColumns.find((c) => c.isIdCol) ?? null;
    const dataColumns = useMemo(() => visibleColumns.filter((c) => !c.isIdCol), [visibleColumns]);
    const isBothSheet = sheetPresence === 'both';

    // Keep the cell under cursor (or viewport center) anchored when zooming the table
    useLayoutEffect(() => {
      const prevZoom = prevZoomRef.current;
      prevZoomRef.current = zoom;
      if (prevZoom === zoom) return;

      const container = scrollContainerRef.current;
      if (!container) return;

      const rect = container.getBoundingClientRect();
      const anchor = zoomAnchorRef?.current ?? null;
      if (zoomAnchorRef) {
        zoomAnchorRef.current = null;
      }

      let ax = container.clientWidth / 2;
      let ay = container.clientHeight / 2;
      if (
        anchor &&
        anchor.clientX >= rect.left &&
        anchor.clientX <= rect.right &&
        anchor.clientY >= rect.top &&
        anchor.clientY <= rect.bottom
      ) {
        ax = anchor.clientX - rect.left;
        ay = anchor.clientY - rect.top;
      }

      const ratio = zoom / prevZoom;
      container.scrollLeft = Math.max(0, (container.scrollLeft + ax) * ratio - ax);
      const top = Math.max(0, (container.scrollTop + ay) * ratio - ay);
      if (!windowRef.current) {
        container.scrollTop = top;
        return;
      }
      // Apply after the new spacer heights commit so measurement corrections cannot undo the anchor.
      const frame = requestAnimationFrame(() => windowRef.current?.position(top, ay));
      return () => cancelAnimationFrame(frame);
    }, [zoom, zoomAnchorRef]);

    // Keep ref map clean when rows/columns change
    useEffect(() => {
      return () => {
        targetElementsRef.current.clear();
      };
    }, []);

    const registerTargetRef = (targetId: string | undefined) => (el: HTMLElement | null) => {
      if (!targetId) return;
      if (el) {
        targetElementsRef.current.set(targetId, el);
      } else {
        targetElementsRef.current.delete(targetId);
      }
    };

    useImperativeHandle(
      ref,
      () => ({
        scrollToTarget: (targetId: string, kind: 'cell' | 'row' | 'header', rowId?: string) => {
          const container = scrollContainerRef.current;
          if (!container) return;
          const center = () => {
            const el = targetElementsRef.current.get(targetId);
            if (!el || !container.isConnected) return;

            const containerRect = container.getBoundingClientRect();
            const elRect = el.getBoundingClientRect();
            const stickyHeaderH = theadRef.current?.getBoundingClientRect().height ?? 48;
            const stickyLeftW = stickyHeaderCellRef.current?.getBoundingClientRect().width ?? 220;

            if (kind === 'header') {
              const isInsideStickyId = Boolean(
                stickyHeaderCellRef.current &&
                (el === stickyHeaderCellRef.current || stickyHeaderCellRef.current.contains(el))
              );
              let targetLeft = 0;
              if (!isInsideStickyId) {
                const visibleW = Math.max(120, container.clientWidth - stickyLeftW);
                targetLeft =
                  container.scrollLeft +
                  (elRect.left - containerRect.left) -
                  stickyLeftW -
                  Math.max(16, (visibleW - elRect.width) / 2);
              }
              container.scrollTo({
                top: container.scrollTop,
                left: Math.max(0, targetLeft),
                behavior: 'smooth',
              });
              return;
            }

            const visibleH = Math.max(80, container.clientHeight - stickyHeaderH);
            const targetTop =
              container.scrollTop +
              (elRect.top - containerRect.top) -
              stickyHeaderH -
              Math.max(16, (visibleH - elRect.height) / 2);

            let targetLeft = container.scrollLeft;
            if (kind === 'row') {
              targetLeft = 0;
            } else {
              const visibleW = Math.max(120, container.clientWidth - stickyLeftW);
              targetLeft =
                container.scrollLeft +
                (elRect.left - containerRect.left) -
                stickyLeftW -
                Math.max(16, (visibleW - elRect.width) / 2);
            }

            container.scrollTo({
              top: Math.max(0, targetTop),
              left: Math.max(0, targetLeft),
              behavior: 'smooth',
            });
          };
          if (
            rowId !== undefined &&
            windowRef.current &&
            !targetElementsRef.current.has(targetId)
          ) {
            windowRef.current.reveal(rowId, center);
          } else center();
        },
      }),
      []
    );

    const columnSizes = useMemo(() => {
      const map: Record<string, { minWidth: number; maxWidth: number }> = dict();
      for (const col of dataColumns) {
        let maxLen = estimateVisualLen(col.label);
        if (col.headerNameDiff) {
          maxLen = Math.max(
            maxLen,
            estimateVisualLen(col.headerNameDiff.A),
            estimateVisualLen(col.headerNameDiff.B)
          );
        }
        if (col.headerCommentDiff?.isDifferent) {
          maxLen = Math.max(
            maxLen,
            estimateVisualLen(col.headerCommentDiff.commentA),
            estimateVisualLen(col.headerCommentDiff.commentB)
          );
        }
        for (const row of rows) {
          if (maxLen > 26) break;
          const cell = row.cells[col.key];
          if (!cell) continue;
          maxLen = Math.max(
            maxLen,
            estimateVisualLen(cell.displayA),
            cell.displayB === cell.displayA ? 0 : estimateVisualLen(cell.displayB)
          );
        }
        if (col.conflictCount > 0 || col.headerNameDiff || col.headerCommentDiff?.isDifferent) {
          if (maxLen > 24) {
            map[col.key] = { minWidth: 300, maxWidth: 460 };
          } else if (maxLen > 12) {
            map[col.key] = { minWidth: 230, maxWidth: 380 };
          } else {
            map[col.key] = { minWidth: 190, maxWidth: 290 };
          }
        } else if (isBothSheet && col.source !== 'both') {
          map[col.key] =
            maxLen > 20 ? { minWidth: 240, maxWidth: 400 } : { minWidth: 185, maxWidth: 300 };
        } else if (maxLen > 26) {
          map[col.key] = { minWidth: 250, maxWidth: 440 };
        } else if (maxLen > 12) {
          map[col.key] = { minWidth: 170, maxWidth: 320 };
        } else {
          map[col.key] = { minWidth: 130, maxWidth: 230 };
        }
      }
      return map;
    }, [dataColumns, rows, isBothSheet]);

    // Keep widths stable when a long value scrolls out of the mounted rows.
    const windowed = rows.length > WINDOW_THRESHOLD;
    const widths = useMemo(
      () => [220, ...dataColumns.map((c) => columnSizes[c.key].minWidth)],
      [dataColumns, columnSizes]
    );
    const hasHeaderDiffs = useMemo(() => {
      if (idHeaderDiff && (!onlyUnresolved || !decisions.idHeaderChoice)) return true;
      if (
        idColumnMeta?.headerCommentDiff?.isDifferent &&
        (!onlyUnresolved || !decisions.headerCommentChoices[idColumnMeta.key])
      )
        return true;
      return dataColumns.some(
        (c) =>
          (c.headerNameDiff && (!onlyUnresolved || !decisions.headerNameChoices[c.key])) ||
          (c.headerCommentDiff?.isDifferent &&
            (!onlyUnresolved || !decisions.headerCommentChoices[c.key])) ||
          (isBothSheet &&
            (c.source === 'only-b' || c.source === 'only-a') &&
            (!onlyUnresolved || decisions.columnIncludes[c.key] === undefined))
      );
    }, [idColumnMeta, dataColumns, isBothSheet, idHeaderDiff, onlyUnresolved, decisions]);

    const renderCommentBlock = ({
      diff,
      chosen,
      onChoose,
      hideKey,
      targetId,
      blameTarget,
    }: {
      diff: CommentDiff;
      chosen: CellChoice | undefined;
      onChoose: (choice: CellChoice) => void;
      hideKey: string;
      targetId?: string;
      blameTarget?: (side: CellChoice) => SvnBlameTarget;
    }) => {
      const { commentA, commentB, isDifferent } = diff;
      if (!commentA && !commentB) return null;
      if (onlyUnresolved && chosen) return null;
      const collapsed = hiddenComments.has(hideKey);
      const Chevron = collapsed ? ChevronRight : ChevronDown;
      const source = !commentB ? 'A' : !commentA ? 'B' : undefined;
      const label = source ? '仅' + source : '';
      const action = (collapsed ? '展开' : '收起') + '批注';
      return (
        <div
          ref={registerTargetRef(targetId)}
          data-source={source}
          className="flex flex-col gap-1 rounded-lg border border-border bg-background p-1 font-normal"
        >
          <button
            type="button"
            aria-expanded={!collapsed}
            aria-label={action}
            title={action}
            onClick={() => onToggleComment(hideKey)}
            className="flex w-full cursor-pointer items-center gap-1 rounded px-1 py-0.5 text-xs font-semibold text-muted-foreground hover:bg-accent hover:text-foreground"
          >
            <Chevron className="size-3.5 shrink-0" />
            <MessageSquareText className="size-3.5 shrink-0" />
            <span>批注</span>
            {label && <span className="comment-label">{label}</span>}
            {chosen && collapsed && <SideBadge side={chosen} className="ml-auto" />}
          </button>
          {!collapsed &&
            (isDifferent ? (
              (['A', 'B'] as const).map((side) => {
                const text = side === 'A' ? commentA : commentB;
                return (
                  <button
                    key={side}
                    type="button"
                    aria-pressed={chosen === side}
                    onClick={() => onChoose(side)}
                    onMouseEnter={(e) => {
                      if (blameTarget) {
                        handleOptionHoverEnter(side, blameTarget(side), e.currentTarget);
                      }
                    }}
                    onMouseLeave={clearSvnHover}
                    className={cn(
                      'flex w-full cursor-pointer items-start gap-1.5 rounded-md border border-transparent py-1.5 pl-2 pr-1 text-left text-xs transition-colors',
                      chosen === side
                        ? side === 'A'
                          ? 'bg-[var(--diff-a-bg)] font-semibold'
                          : 'bg-[var(--diff-b-bg)] font-semibold'
                        : chosen
                          ? 'text-muted-foreground opacity-50 hover:bg-accent/60 hover:opacity-80'
                          : 'font-medium hover:bg-accent/70'
                    )}
                  >
                    <SideBadge side={side} size="sm" />
                    <span className="block max-h-[12vh] min-w-0 flex-1 overflow-y-auto pr-1.5">
                      <span className="flex items-start gap-1.5">
                        <span className="min-w-0 flex-1 whitespace-pre-wrap [overflow-wrap:anywhere] leading-[1.45]">
                          {text || <span className="italic text-muted-foreground">(无批注)</span>}
                        </span>
                        {chosen === side && (
                          <Check
                            className={cn(
                              'sticky top-[1px] mt-[1px] size-3.5 shrink-0',
                              side === 'A' ? 'text-[var(--diff-a)]' : 'text-[var(--diff-b)]'
                            )}
                            strokeWidth={2.4}
                          />
                        )}
                      </span>
                    </span>
                  </button>
                );
              })
            ) : (
              <div className="max-h-[24vh] overflow-y-auto px-1 text-xs whitespace-pre-wrap text-muted-foreground [overflow-wrap:anywhere]">
                {commentA || commentB}
              </div>
            ))}
        </div>
      );
    };

    const renderHeaderCommentBlock = (col: ColumnMeta) => {
      const diff = col.headerCommentDiff;
      const chosen = diff.isDifferent ? decisions.headerCommentChoices[col.key] : undefined;
      return renderCommentBlock({
        diff,
        chosen,
        onChoose: (choice) => onChooseHeaderComment(col.key, choice),
        hideKey: makeHeaderCommentTargetId(col.key),
        targetId: diff.isDifferent ? makeHeaderCommentTargetId(col.key) : undefined,
        blameTarget: diff.isDifferent
          ? (side) => makeSvnTarget('header-comment', col, side)
          : undefined,
      });
    };

    if (rows.length === 0 && !hasHeaderDiffs) {
      return (
        <div className="flex flex-1 flex-col items-center justify-center gap-3 bg-background text-muted-foreground">
          <FilterX className="size-7 stroke-[1.6]" />
          <div className="text-sm font-semibold text-foreground">无匹配行</div>
          <Button variant="outline" size="sm" onClick={onResetFilters}>
            显示全部
          </Button>
        </div>
      );
    }

    const idHeaderCommentDiff = idColumnMeta?.headerCommentDiff;
    const hasIdHeaderCommentDiff = !!idHeaderCommentDiff?.isDifferent;
    const idHeaderCommentChosen =
      idColumnMeta && hasIdHeaderCommentDiff
        ? decisions.headerCommentChoices[idColumnMeta.key]
        : undefined;
    const idHeaderCommentTargetId =
      idColumnMeta && hasIdHeaderCommentDiff
        ? makeHeaderCommentTargetId(idColumnMeta.key)
        : undefined;
    const idHeaderCommentSource = idHeaderCommentDiff
      ? !idHeaderCommentDiff.commentB
        ? 'A'
        : !idHeaderCommentDiff.commentA
          ? 'B'
          : undefined
      : undefined;

    return (
      <div ref={scrollContainerRef} className="min-h-0 flex-1 overflow-auto bg-background">
        <table
          aria-rowcount={rows.length + 1}
          style={
            windowed
              ? {
                  zoom,
                  tableLayout: 'fixed',
                  minWidth: widths.reduce((a, b) => a + b, 0),
                  overflowAnchor: 'none',
                }
              : { zoom }
          }
          className="w-full border-separate border-spacing-0 bg-background text-sm tabular-nums select-text"
        >
          {windowed && (
            <colgroup>
              {widths.map((width, i) => (
                <col key={i} style={{ width }} />
              ))}
            </colgroup>
          )}
          <thead ref={theadRef}>
            <tr>
              <th
                ref={stickyHeaderCellRef}
                data-source={idHeaderCommentSource}
                data-decided={!hasIdHeaderCommentDiff || !!idHeaderCommentChosen}
                className={cn(
                  'sticky top-0 left-0 z-20 min-w-[220px] max-w-[290px] border-r-2 border-b border-r-zinc-300 border-b-border bg-background px-4 py-3 text-left align-top text-[13.5px] font-semibold text-foreground dark:border-r-zinc-700',
                  hasIdHeaderCommentDiff && 'diff-cell-frame',
                  focusedTargetId === idHeaderCommentTargetId && 'diff-target-focused'
                )}
              >
                <div className="flex flex-col gap-2">
                  <div className="flex items-center gap-2">
                    <span className="whitespace-pre-wrap break-words">
                      {(idHeaderDiff && decisions.idHeaderChoice
                        ? idHeaderDiff[decisions.idHeaderChoice]
                        : idHeaderDiff
                          ? 'ID 列名'
                          : idColumnHeader) || '(空表头)'}
                    </span>
                    <Badge variant="muted">{rows.length}</Badge>
                  </div>
                  {idHeaderDiff && (!onlyUnresolved || !decisions.idHeaderChoice) && (
                    <div
                      ref={registerTargetRef(ID_HEADER_TARGET)}
                      className={cn(
                        'flex flex-col gap-1 rounded-lg border p-1.5',
                        !decisions.idHeaderChoice && 'diff-frame',
                        focusedTargetId === ID_HEADER_TARGET && 'diff-target-focused'
                      )}
                    >
                      {(['A', 'B'] as const).map((side) => (
                        <button
                          key={side}
                          type="button"
                          aria-pressed={decisions.idHeaderChoice === side}
                          className={cn(
                            'flex cursor-pointer items-start gap-2 rounded p-1 text-left text-sm hover:bg-accent',
                            decisions.idHeaderChoice === side && 'bg-accent'
                          )}
                          onClick={() => onChooseIdHeader(side)}
                          onMouseEnter={(e) => {
                            if (idColumnMeta) {
                              handleOptionHoverEnter(
                                side,
                                makeSvnTarget('header-name', idColumnMeta, side),
                                e.currentTarget
                              );
                            }
                          }}
                          onMouseLeave={clearSvnHover}
                        >
                          <SideBadge side={side} />
                          <span className="min-w-0 flex-1 whitespace-pre-wrap [overflow-wrap:anywhere] leading-[1.4]">
                            {idHeaderDiff[side] || '(空表头)'}
                          </span>
                          {decisions.idHeaderChoice === side && (
                            <Check className="mt-[1px] size-4 shrink-0" />
                          )}
                        </button>
                      ))}
                    </div>
                  )}
                  {idColumnMeta && renderHeaderCommentBlock(idColumnMeta)}
                </div>
              </th>

              {dataColumns.map((col) => {
                const isColToggleable =
                  isBothSheet && (col.source === 'only-b' || col.source === 'only-a');
                const colDecision = isColToggleable ? decisions.columnIncludes?.[col.key] : true;
                const colSource =
                  col.source === 'only-a' ? 'A' : col.source === 'only-b' ? 'B' : undefined;
                const isColExcluded = colDecision === false;
                const colTargetId = makeColumnTargetId(col.key);
                const hasHeaderNameDiff = !!col.headerNameDiff;
                const headerNameChosen = decisions.headerNameChoices[col.key];
                const headerNameTargetId = hasHeaderNameDiff
                  ? makeHeaderNameTargetId(col.key)
                  : undefined;
                const headerCommentDiff = col.headerCommentDiff;
                const hasHeaderCommentDiff = headerCommentDiff.isDifferent;
                const headerCommentChosen = decisions.headerCommentChoices[col.key];
                const headerCommentTargetId = hasHeaderCommentDiff
                  ? makeHeaderCommentTargetId(col.key)
                  : undefined;
                const headerCommentSource = !headerCommentDiff.commentB
                  ? 'A'
                  : !headerCommentDiff.commentA
                    ? 'B'
                    : undefined;
                const colResolved =
                  (!isColToggleable || colDecision !== undefined) &&
                  (!hasHeaderNameDiff || !!headerNameChosen) &&
                  (!hasHeaderCommentDiff || !!headerCommentChosen);
                const isColFocused =
                  focusedTargetId === colTargetId ||
                  focusedTargetId === headerNameTargetId ||
                  focusedTargetId === headerCommentTargetId;

                return (
                  <th
                    key={col.key}
                    data-source={colSource ?? (!hasHeaderNameDiff ? headerCommentSource : undefined)}
                    data-decided={colResolved}
                    style={columnSizes[col.key]}
                    ref={registerTargetRef(isColToggleable ? colTargetId : undefined)}
                    className={cn(
                      'sticky top-0 z-10 border-r border-b border-border bg-background px-3.5 py-3 text-left align-top text-[13.5px] font-semibold text-foreground last:border-r-0',
                      isColToggleable && 'diff-column-frame',
                      (hasHeaderNameDiff || hasHeaderCommentDiff) && 'diff-cell-frame',
                      isColFocused && 'diff-target-focused'
                    )}
                  >
                    <div className="flex flex-col gap-2">
                      <div className="flex flex-col gap-2">
                        {hasHeaderNameDiff &&
                        col.headerNameDiff &&
                        (!onlyUnresolved || !headerNameChosen) ? (
                          <div
                            ref={registerTargetRef(headerNameTargetId)}
                            className="flex flex-col gap-1 font-normal"
                          >
                            {(['A', 'B'] as const).map((side) => (
                              <button
                                key={side}
                                type="button"
                                aria-pressed={headerNameChosen === side}
                                onClick={() => onChooseHeaderName(col.key, side)}
                                onMouseEnter={(e) =>
                                  handleOptionHoverEnter(
                                    side,
                                    makeSvnTarget('header-name', col, side),
                                    e.currentTarget
                                  )
                                }
                                onMouseLeave={clearSvnHover}
                                className={cn(
                                  'flex w-full cursor-pointer items-start justify-between gap-2 rounded-md border border-transparent px-2 py-1.5 text-left text-[13.5px] transition-colors',
                                  headerNameChosen === side
                                    ? side === 'A'
                                      ? 'bg-[var(--diff-a-bg)] font-semibold text-foreground'
                                      : 'bg-[var(--diff-b-bg)] font-semibold text-foreground'
                                    : headerNameChosen
                                      ? 'font-normal text-muted-foreground opacity-45 hover:bg-accent/60 hover:opacity-80'
                                      : 'font-semibold text-foreground hover:bg-accent/70'
                                )}
                              >
                                <span className="flex min-w-0 flex-1 items-start gap-2">
                                  <SideBadge side={side} />
                                  <span className="min-w-0 flex-1 whitespace-pre-wrap break-words [overflow-wrap:anywhere] leading-[1.4]">
                                    {col.headerNameDiff![side] || (
                                      <span className="italic text-muted-foreground">(空表头)</span>
                                    )}
                                  </span>
                                </span>
                                {headerNameChosen === side && (
                                  <Check
                                    className={cn(
                                      'mt-[1px] size-4 shrink-0',
                                      side === 'A'
                                        ? 'text-[var(--diff-a)]'
                                        : 'text-[var(--diff-b)]'
                                    )}
                                    strokeWidth={2.4}
                                  />
                                )}
                              </button>
                            ))}
                          </div>
                        ) : (
                          <div className="flex flex-wrap items-center gap-1.5">
                            <span
                              className={cn(
                                'whitespace-pre-wrap break-words',
                                isColExcluded && 'text-muted-foreground line-through'
                              )}
                            >
                              {(col.headerNameDiff && headerNameChosen
                                ? col.headerNameDiff[headerNameChosen]
                                : col.label) || '(空表头)'}
                            </span>
                          </div>
                        )}

                        {isColToggleable && (
                          <InclusionButtons
                            subject={`列「${col.label || '(空表头)'}」`}
                            decision={colDecision}
                            source={colSource}
                            onDecide={(include) => onToggleColumnInclude(col.key, include)}
                            suppressIncludeTitle={Boolean(
                              colSource && svnResolvers?.[colSource]?.available
                            )}
                            onIncludeMouseEnter={
                              colSource
                                ? (el) =>
                                    handleOptionHoverEnter(
                                      colSource,
                                      makeSvnTarget('column', col, colSource),
                                      el
                                    )
                                : undefined
                            }
                            onIncludeMouseLeave={clearSvnHover}
                          />
                        )}
                      </div>
                      {renderHeaderCommentBlock(col)}
                    </div>
                  </th>
                );
              })}
            </tr>
          </thead>

          <tbody>
            {rows.length === 0 ? (
              <tr>
                <td
                  colSpan={dataColumns.length + 1}
                  className="border-b border-border px-6 py-10 text-center text-muted-foreground"
                >
                  <div className="flex flex-col items-center justify-center gap-2.5">
                    <span className="text-sm font-medium text-foreground">
                      当前筛选下无差异数据行（上方表头存在列名、新增列或批注变动）
                    </span>
                    <Button variant="outline" size="sm" onClick={onResetFilters}>
                      显示全部行
                    </Button>
                  </div>
                </td>
              </tr>
            ) : (
              <TableRows
                ref={windowRef}
                rows={rows}
                container={scrollContainerRef}
                header={theadRef}
                zoom={zoom}
                columns={widths.length}
              >
                {(row, index, measure) => {
                  const isToggleable = row.status === 'added-b' || row.status === 'only-a';
                  const rowDecision: boolean | undefined = isToggleable
                    ? decisions.rowIncludes[row.id]
                    : true;
                  const rowSource =
                    row.status === 'only-a' ? 'A' : row.status === 'added-b' ? 'B' : undefined;
                  const isRowExcluded = rowDecision === false;
                  const rowTargetId = makeRowTargetId(row.id);
                  const idCommentDiff = idColumnMeta
                    ? row.cells[idColumnMeta.key]?.commentDiff
                    : undefined;
                  const hasIdCommentDiff = isBothSheet && !!idCommentDiff?.isDifferent;
                  const idCommentTargetId =
                    idColumnMeta && hasIdCommentDiff
                      ? makeCellCommentTargetId(row.id, idColumnMeta.key)
                      : undefined;
                  const idCommentChosen =
                    idColumnMeta && hasIdCommentDiff
                      ? decisions.cellCommentChoices[makeCellKey(row.id, idColumnMeta.key)]
                      : undefined;
                  const isRowFocused =
                    focusedTargetId === rowTargetId || focusedTargetId === idCommentTargetId;

                  return (
                    <tr
                      key={row.id}
                      aria-rowindex={index + 2}
                      data-index={index}
                      ref={measure}
                      className="bg-background transition-colors"
                    >
                      <td
                        data-source={rowSource}
                        data-decided={
                          isToggleable ? rowDecision !== undefined : Boolean(idCommentChosen)
                        }
                        ref={registerTargetRef(isToggleable ? rowTargetId : undefined)}
                        className={cn(
                          'sticky left-0 z-10 min-w-[220px] max-w-[290px] border-r-2 border-b border-r-zinc-300 border-b-border bg-background px-4 py-3 align-top dark:border-r-zinc-700',
                          isToggleable
                            ? 'diff-row-frame'
                            : hasIdCommentDiff && 'diff-cell-frame',
                          isRowFocused && 'diff-target-focused'
                        )}
                      >
                        <div className="flex flex-col gap-2.5">
                          <div className="flex items-start">
                            <span
                              className={cn(
                                'text-sm font-semibold text-foreground whitespace-pre-wrap break-words [overflow-wrap:anywhere]',
                                isRowExcluded && 'text-muted-foreground line-through'
                              )}
                            >
                              {row.displayId}
                            </span>
                          </div>

                          {isToggleable && (
                            <InclusionButtons
                              subject={`行「${row.displayId}」`}
                              decision={rowDecision}
                              source={rowSource}
                              onDecide={(include) => onToggleRowInclude(row.id, include)}
                              suppressIncludeTitle={Boolean(
                                rowSource && svnResolvers?.[rowSource]?.available
                              )}
                              onIncludeMouseEnter={
                                rowSource
                                  ? (el) =>
                                      handleOptionHoverEnter(
                                        rowSource,
                                        { kind: 'row', sheetName, rowId: row.id },
                                        el
                                      )
                                  : undefined
                              }
                              onIncludeMouseLeave={clearSvnHover}
                            />
                          )}
                          {idColumnMeta && hasIdCommentDiff && idCommentDiff && idCommentTargetId &&
                            renderCommentBlock({
                              diff: idCommentDiff,
                              chosen: idCommentChosen,
                              onChoose: (choice) =>
                                onChooseCellComment(row.id, idColumnMeta.key, choice),
                              hideKey: idCommentTargetId,
                              targetId: idCommentTargetId,
                              blameTarget: (side) =>
                                makeSvnTarget('cell-comment', idColumnMeta, side, row.id),
                            })}
                        </div>
                      </td>

                      {dataColumns.map((col) => {
                        const isColExcluded =
                          isBothSheet &&
                          (col.source === 'only-b' || col.source === 'only-a') &&
                          decisions.columnIncludes?.[col.key] === false;
                        const cell = row.cells[col.key];
                        if (!cell) {
                          return (
                            <td
                              key={col.key}
                              style={columnSizes[col.key]}
                              className={cn(
                                'border-r border-b border-border px-3.5 py-3 align-top last:border-r-0',
                                (isColExcluded || isRowExcluded) && 'opacity-40'
                              )}
                            >
                              <span className="italic text-muted-foreground/65">—</span>
                            </td>
                          );
                        }

                        if (row.status === 'conflict' && cell.isDifferent) {
                          const key = makeCellKey(row.id, col.key);
                          const chosen = decisions.cellChoices[key];
                          const commentDiff = cell.commentDiff;
                          const hasCommentDiff = !!commentDiff?.isDifferent;
                          const commentChosen = decisions.cellCommentChoices[key];
                          const resolved =
                            (!cell.isContentDifferent || !!chosen) &&
                            (!hasCommentDiff || !!commentChosen);
                          const cellTargetId = makeCellTargetId(row.id, col.key);
                          const commentTargetId = hasCommentDiff
                            ? makeCellCommentTargetId(row.id, col.key)
                            : undefined;
                          const isCellFocused =
                            focusedTargetId === cellTargetId || focusedTargetId === commentTargetId;

                          return (
                            <td
                              key={col.key}
                              data-decided={resolved}
                              style={columnSizes[col.key]}
                              ref={registerTargetRef(cellTargetId)}
                              className={cn(
                                'diff-cell-frame border-r border-b border-border p-2.5 align-top last:border-r-0',
                                isCellFocused && 'diff-target-focused'
                              )}
                            >
                              <div className="flex flex-col gap-1.5 bg-background">
                                {cell.isContentDifferent && (!onlyUnresolved || !chosen) ? (
                                  <>
                                    <button
                                      type="button"
                                      onClick={() => onChooseCell(row.id, col.key, 'A')}
                                      onMouseEnter={(e) =>
                                        handleOptionHoverEnter(
                                          'A',
                                          makeSvnTarget('cell', col, 'A', row.id),
                                          e.currentTarget
                                        )
                                      }
                                      onMouseLeave={clearSvnHover}
                                      className={cn(
                                        'flex w-full cursor-pointer items-start justify-between gap-2 rounded-md border border-transparent px-2.5 py-2 text-left text-sm transition-colors',
                                        chosen === 'A'
                                          ? 'bg-[var(--diff-a-bg)] font-semibold text-foreground'
                                          : chosen === 'B'
                                            ? 'font-normal text-muted-foreground opacity-45 hover:bg-accent/60 hover:opacity-80'
                                            : 'font-medium text-foreground hover:bg-accent/70'
                                      )}
                                    >
                                      <span className="flex min-w-0 flex-1 items-start gap-2">
                                        <SideBadge side="A" />
                                        <span className="min-w-0 flex-1 whitespace-pre-wrap break-words [overflow-wrap:anywhere] leading-[1.55]">
                                          {cell.displayA || (
                                            <span className="italic text-muted-foreground">(空)</span>
                                          )}
                                        </span>
                                      </span>
                                      {chosen === 'A' && (
                                        <Check
                                          className="mt-[1px] size-4 shrink-0 text-[var(--diff-a)]"
                                          strokeWidth={2.4}
                                        />
                                      )}
                                    </button>

                                    <button
                                      type="button"
                                      onClick={() => onChooseCell(row.id, col.key, 'B')}
                                      onMouseEnter={(e) =>
                                        handleOptionHoverEnter(
                                          'B',
                                          makeSvnTarget('cell', col, 'B', row.id),
                                          e.currentTarget
                                        )
                                      }
                                      onMouseLeave={clearSvnHover}
                                      className={cn(
                                        'flex w-full cursor-pointer items-start justify-between gap-2 rounded-md border border-transparent px-2.5 py-2 text-left text-sm transition-colors',
                                        chosen === 'B'
                                          ? 'bg-[var(--diff-b-bg)] font-semibold text-foreground'
                                          : chosen === 'A'
                                            ? 'font-normal text-muted-foreground opacity-45 hover:bg-accent/60 hover:opacity-80'
                                            : 'font-medium text-foreground hover:bg-accent/70'
                                      )}
                                    >
                                      <span className="flex min-w-0 flex-1 items-start gap-2">
                                        <SideBadge side="B" />
                                        <span className="min-w-0 flex-1 whitespace-pre-wrap break-words [overflow-wrap:anywhere] leading-[1.55]">
                                          {cell.displayB || (
                                            <span className="italic text-muted-foreground">(空)</span>
                                          )}
                                        </span>
                                      </span>
                                      {chosen === 'B' && (
                                        <Check
                                          className="mt-[1px] size-4 shrink-0 text-[var(--diff-b)]"
                                          strokeWidth={2.4}
                                        />
                                      )}
                                    </button>
                                  </>
                                ) : (
                                  <div className="whitespace-pre-wrap break-words [overflow-wrap:anywhere] px-2.5 py-2 leading-[1.55] font-normal text-foreground">
                                    {(chosen === 'B' ? cell.displayB : cell.displayA) || (
                                      <span className="italic text-muted-foreground/65">—</span>
                                    )}
                                  </div>
                                )}
                                {commentDiff && hasCommentDiff && commentTargetId &&
                                  renderCommentBlock({
                                    diff: commentDiff,
                                    chosen: commentChosen,
                                    onChoose: (choice) =>
                                      onChooseCellComment(row.id, col.key, choice),
                                    hideKey: commentTargetId,
                                    targetId: commentTargetId,
                                    blameTarget: (side) =>
                                      makeSvnTarget('cell-comment', col, side, row.id),
                                  })}
                              </div>
                            </td>
                          );
                        }

                        const text =
                          col.source === 'only-b' || row.status === 'added-b'
                            ? cell.displayB
                            : cell.displayA;
                        return (
                          <td
                            key={col.key}
                            style={columnSizes[col.key]}
                            className={cn(
                              'border-r border-b border-border px-3.5 py-3 align-top last:border-r-0',
                              (isColExcluded || isRowExcluded) && 'opacity-40'
                            )}
                          >
                            {text ? (
                              <div className="whitespace-pre-wrap break-words [overflow-wrap:anywhere] leading-[1.55] font-normal text-foreground">
                                {text}
                              </div>
                            ) : (
                              <span className="italic text-muted-foreground/65">—</span>
                            )}
                          </td>
                        );
                      })}
                    </tr>
                  );
                }}
              </TableRows>
            )}
          </tbody>
        </table>
        <SvnHoverTooltip hover={svnHover} />
      </div>
    );
  }
);
DiffTable.displayName = 'DiffTable';

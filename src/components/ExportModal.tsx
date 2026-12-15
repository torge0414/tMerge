import React, { useState } from 'react';
import { Check, Download } from 'lucide-react';
import { isDesktopApp } from '../lib/desktopBridge';
import { cn } from '../lib/utils';
import { ExclusiveSheetBadge } from './Inclusion';
import { Badge } from './ui/badge';
import { Button } from './ui/button';
import { Dialog, DialogContent } from './ui/dialog';
import { Input } from './ui/input';
import type { SheetDecision, SheetPresence } from '../types';

export interface SheetExportSummaryItem {
  sheetName: string;
  presence: SheetPresence;
  hasChanges: boolean;
  decision: SheetDecision;
  unresolvedCount: number;
  outputRows: number;
}

interface ExportModalProps {
  open: boolean;
  pendingTotal: number;
  sheetItems: SheetExportSummaryItem[];
  defaultFileName: string;
  includedSheetCount: number;
  onJumpToSheet: (sheetName: string) => void;
  onClose: () => void;
  onConfirmExport: (options: { fileName: string; includeChangeLogSheet: boolean }) => void;
}

export const ExportModal: React.FC<ExportModalProps> = ({
  open,
  pendingTotal,
  sheetItems,
  defaultFileName,
  includedSheetCount,
  onJumpToSheet,
  onClose,
  onConfirmExport,
}) => {
  const [fileName, setFileName] = useState(defaultFileName);
  const [includeChangeLogSheet, setIncludeChangeLogSheet] = useState(false);

  const desktop = isDesktopApp();

  const finalSheetCount = includedSheetCount;
  const finalOutputRows = sheetItems.reduce(
    (sum, item) => sum + (item.decision === 'include' ? item.outputRows : 0),
    0
  );

  return (
    <Dialog open={open} onOpenChange={(next) => !next && onClose()}>
      <DialogContent
        title="导出 Excel"
        onClose={onClose}
        footer={
          <>
            <Button variant="outline" size="default" onClick={onClose}>
              取消
            </Button>
            <Button
              variant="default"
              size="default"
              disabled={!finalSheetCount || pendingTotal > 0}
              onClick={() =>
                onConfirmExport({
                  fileName: fileName.trim() || defaultFileName,
                  includeChangeLogSheet,
                })
              }
            >
              <Download className="size-3.5" />
              {desktop ? '另存为' : '导出'}
            </Button>
          </>
        }
      >
        <div className="grid grid-cols-2 gap-3">
          <div className="rounded-lg border border-border bg-muted/40 px-3.5 py-3">
            <div className="text-xs font-medium text-muted-foreground">导出页签</div>
            <div className="mt-1 text-lg font-bold text-foreground">
              {finalSheetCount}/{sheetItems.length}
            </div>
          </div>
          <div className="rounded-lg border border-border bg-muted/40 px-3.5 py-3">
            <div className="text-xs font-medium text-muted-foreground">输出行数</div>
            <div className="mt-1 text-lg font-bold text-foreground">{finalOutputRows}</div>
          </div>
        </div>

        <div className="max-h-[196px] overflow-y-auto rounded-lg border border-border bg-background">
          {sheetItems.map((item) => {
            const unresolved = item.unresolvedCount;
            const isPendingSheet = item.decision === 'pending';
            const isExcluded = item.decision === 'exclude';
            const canJump = isPendingSheet || (item.decision === 'include' && unresolved > 0);
            const displayRows = item.outputRows;

            return (
              <div
                key={item.sheetName}
                onClick={() => {
                  if (canJump) onJumpToSheet(item.sheetName);
                }}
                className={cn(
                  'flex items-center justify-between gap-2 border-b border-border px-3.5 py-2.5 text-[13.5px] last:border-b-0',
                  canJump && 'cursor-pointer hover:bg-accent/60'
                )}
              >
                <div className="flex min-w-0 items-center gap-2">
                  <span
                    className={cn(
                      'truncate font-medium text-foreground',
                      isExcluded && 'text-muted-foreground line-through'
                    )}
                  >
                    {item.sheetName}
                  </span>
                  {item.presence !== 'both' ? (
                    <ExclusiveSheetBadge presence={item.presence} decision={item.decision} />
                  ) : unresolved > 0 ? (
                    <Badge variant="warning">待决 {unresolved}</Badge>
                  ) : item.hasChanges ? (
                    <Badge variant="success">
                      <Check className="size-2.5" /> 已决
                    </Badge>
                  ) : (
                    <Badge variant="muted">一致</Badge>
                  )}
                </div>
                <span className="shrink-0 text-xs font-medium text-muted-foreground">
                  {item.decision === 'include' ? `${displayRows} 行` : '—'}
                </span>
              </div>
            );
          })}
        </div>

        <div className="flex flex-col gap-1.5">
          <label htmlFor="out-filename" className="text-[13px] font-semibold text-muted-foreground">
            文件名
          </label>
          <Input id="out-filename" value={fileName} onChange={(e) => setFileName(e.target.value)} />
        </div>

        <button
          type="button"
          onClick={() => setIncludeChangeLogSheet((v) => !v)}
          className="flex w-full cursor-pointer items-center justify-between rounded-lg border border-border bg-muted/35 px-3 py-2 text-left transition-colors hover:bg-accent/60"
        >
          <span className="text-[13.5px] font-medium text-foreground">附加变更日志页签</span>
          <span
            className={cn(
              'flex size-4.5 items-center justify-center rounded border transition-colors',
              includeChangeLogSheet
                ? 'border-[var(--diff-add)] bg-[var(--diff-add)] text-white dark:text-zinc-950'
                : 'border-input bg-background'
            )}
          >
            {includeChangeLogSheet && <Check className="size-3" strokeWidth={3} />}
          </span>
        </button>
      </DialogContent>
    </Dialog>
  );
};

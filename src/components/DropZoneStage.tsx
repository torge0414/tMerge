import React, { useRef, useState } from 'react';
import { Check, FileSpreadsheet, FolderOpen, Trash2 } from 'lucide-react';
import { cn } from '../lib/utils';
import { Button } from './ui/button';
import { SideBadge } from './ui/side-badge';
import type { ParsedWorkbook } from '../types';

interface DropZoneStageProps {
  wbA: ParsedWorkbook | null;
  wbB: ParsedWorkbook | null;
  onFileSelected: (slot: 'A' | 'B', file: File) => void;
  onPickFileClick: (slot: 'A' | 'B', fallbackInput: HTMLInputElement | null) => void;
  onClearSlot: (slot: 'A' | 'B') => void;
}

export const DropZoneStage: React.FC<DropZoneStageProps> = ({
  wbA,
  wbB,
  onFileSelected,
  onPickFileClick,
  onClearSlot,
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

  const renderBay = (slot: 'A' | 'B', wb: ParsedWorkbook | null) => {
    const isA = slot === 'A';
    const inputRef = isA ? inputARef : inputBRef;

    return (
      <div
        onDragOver={(e) => {
          e.preventDefault();
          setDragSlot(slot);
        }}
        onDragLeave={() => setDragSlot((prev) => (prev === slot ? null : prev))}
        onDrop={handleDrop(slot)}
        className={cn(
          'flex min-h-[248px] flex-col justify-between gap-5 rounded-xl border border-dashed border-border bg-card/75 p-6 transition-all',
          wb && 'border-solid',
          dragSlot === slot &&
            (isA
              ? 'border-solid border-[var(--diff-a)] bg-[var(--diff-a-bg)]'
              : 'border-solid border-[var(--diff-b)] bg-[var(--diff-b-bg)]')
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

        <div className="flex items-center justify-between">
          <div className="inline-flex items-center gap-2 text-sm font-semibold text-foreground">
            <SideBadge side={slot} />
            <span>表</span>
          </div>
          {wb && (
            <Button
              variant="ghost"
              size="icon-xs"
              title="清除"
              onClick={() => onClearSlot(slot)}
            >
              <Trash2 className="size-4" />
            </Button>
          )}
        </div>

        <div className="flex flex-col gap-2.5">
          <div
            className={cn(
              'flex size-10 items-center justify-center rounded-lg border border-border bg-background text-muted-foreground',
              wb &&
                (isA
                  ? 'border-[var(--diff-a-border)] bg-[var(--diff-a-bg)] text-[var(--diff-a)]'
                  : 'border-[var(--diff-b-border)] bg-[var(--diff-b-bg)] text-[var(--diff-b)]')
            )}
          >
            {wb ? <Check className="size-5" /> : <FileSpreadsheet className="size-5" />}
          </div>
          <div className="text-base font-semibold tracking-tight text-foreground break-all">
            {wb ? wb.fileName : '拖入 Excel 文件'}
          </div>
          <div className="text-[13px] font-medium text-muted-foreground">
            {wb
              ? `${wb.sheetNames.length} 个页签 · ${wb.sheetNames.slice(0, 3).join(' / ')}${
                  wb.sheetNames.length > 3 ? ' ...' : ''
                }`
              : '.xlsx / .xls / .csv'}
          </div>
        </div>

        <div>
          <Button
            variant={wb ? 'outline' : 'default'}
            size="default"
            onClick={() => onPickFileClick(slot, inputRef.current)}
          >
            <FolderOpen className="size-4" />
            {wb ? '更换文件' : '选择文件'}
          </Button>
        </div>
      </div>
    );
  };

  return (
    <div className="flex flex-1 flex-col items-center justify-center overflow-y-auto p-8">
      <div className="flex w-full max-w-[780px] flex-col gap-7">
        <div className="flex flex-col gap-1.5">
          <h1 className="text-2xl font-bold tracking-tight text-foreground">
            导入两张表格
          </h1>
          <p className="text-sm font-medium text-muted-foreground">
            按首列 ID 与页签自动比对
          </p>
        </div>

        <div className="grid grid-cols-2 items-stretch gap-5">
          {renderBay('A', wbA)}
          {renderBay('B', wbB)}
        </div>
      </div>
    </div>
  );
};

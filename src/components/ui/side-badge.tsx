import * as React from 'react';
import { cn } from '../../lib/utils';

interface SideBadgeProps extends React.HTMLAttributes<HTMLSpanElement> {
  side: 'A' | 'B';
  size?: 'sm' | 'md';
}

export function SideBadge({ side, size = 'md', className, ...props }: SideBadgeProps) {
  return (
    <span
      className={cn(
        'side-badge inline-flex shrink-0 items-center justify-center rounded border p-0 font-bold select-none',
        size === 'sm' ? 'h-[16px] w-[16px] text-[10px]' : 'h-[18px] w-[18px] text-[11px]',
        side === 'A'
          ? 'border-[var(--diff-a-border)] bg-[var(--diff-a-bg)] text-[var(--diff-a)]'
          : 'border-[var(--diff-b-border)] bg-[var(--diff-b-bg)] text-[var(--diff-b)]',
        className
      )}
      {...props}
    >
      <span className="side-badge-glyph">{side}</span>
    </span>
  );
}

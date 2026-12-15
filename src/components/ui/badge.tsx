import * as React from 'react';
import { cva, type VariantProps } from 'class-variance-authority';
import { cn } from '../../lib/utils';

const badgeVariants = cva(
  'inline-flex shrink-0 items-center gap-1 rounded-md border px-2 py-0.5 text-xs leading-tight font-semibold tabular-nums select-none',
  {
    variants: {
      variant: {
        default: 'border-transparent bg-primary text-primary-foreground',
        secondary: 'border-border bg-secondary text-secondary-foreground',
        muted: 'border-transparent bg-muted text-muted-foreground',
        outline: 'border-border bg-transparent text-muted-foreground',
        info: 'border-[var(--diff-a-border)] bg-[var(--diff-a-bg)] text-[var(--diff-a)]',
        purple: 'border-[var(--diff-b-border)] bg-[var(--diff-b-bg)] text-[var(--diff-b)]',
        success: 'border-[var(--diff-add-border)] bg-[var(--diff-add-bg)] text-[var(--diff-add)]',
        warning: 'border-[var(--diff-warn-border)] bg-[var(--diff-warn-bg)] text-[var(--diff-warn-ink)]',
      },
    },
    defaultVariants: {
      variant: 'secondary',
    },
  }
);

export interface BadgeProps
  extends React.HTMLAttributes<HTMLSpanElement>,
    VariantProps<typeof badgeVariants> {}

export function Badge({ className, variant, ...props }: BadgeProps) {
  return <span className={cn(badgeVariants({ variant }), className)} {...props} />;
}

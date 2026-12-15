import * as React from 'react';
import { cva, type VariantProps } from 'class-variance-authority';
import { cn } from '../../lib/utils';

const buttonVariants = cva(
  'relative inline-flex shrink-0 cursor-pointer items-center justify-center gap-1.5 rounded-lg border leading-none font-medium whitespace-nowrap transition-[background-color,border-color,color,box-shadow,opacity] outline-none select-none focus-visible:ring-2 focus-visible:ring-ring disabled:pointer-events-none disabled:opacity-45 [&_svg]:pointer-events-none [&_svg]:shrink-0',
  {
    variants: {
      variant: {
        default:
          'border-primary bg-primary text-primary-foreground shadow-xs hover:bg-primary/90 active:scale-[0.99]',
        outline:
          'border-input bg-card text-foreground shadow-xs hover:bg-accent hover:text-accent-foreground dark:bg-card/80 dark:hover:bg-accent/70',
        secondary:
          'border-transparent bg-secondary text-secondary-foreground hover:bg-secondary/80',
        ghost:
          'border-transparent bg-transparent text-muted-foreground hover:bg-accent hover:text-accent-foreground',
        success:
          'border-[var(--diff-add-border)] bg-[var(--diff-add-bg)] text-[var(--diff-add)] hover:bg-[var(--diff-add)] hover:text-white dark:hover:text-zinc-950',
        'success-solid':
          'border-[var(--diff-add)] bg-[var(--diff-add)] text-white dark:text-zinc-950 font-semibold hover:opacity-90',
        destructive:
          'border-destructive/30 bg-destructive/10 text-destructive hover:bg-destructive hover:text-destructive-foreground',
      },
      size: {
        xs: 'h-7 rounded-md px-2.5 text-xs',
        sm: 'h-8 rounded-md px-3 text-[13px]',
        default: 'h-9 px-3.5 text-[13.5px]',
        lg: 'h-10 px-4 text-sm',
        icon: 'size-9 p-0',
        'icon-sm': 'size-8 rounded-md p-0',
        'icon-xs': 'size-7 rounded-md p-0',
      },
    },
    defaultVariants: {
      variant: 'outline',
      size: 'default',
    },
  }
);

export interface ButtonProps
  extends React.ButtonHTMLAttributes<HTMLButtonElement>,
    VariantProps<typeof buttonVariants> {}

export const Button = React.forwardRef<HTMLButtonElement, ButtonProps>(
  ({ className, variant, size, type = 'button', ...props }, ref) => (
    <button
      ref={ref}
      type={type}
      className={cn(buttonVariants({ variant, size }), className)}
      {...props}
    />
  )
);
Button.displayName = 'Button';

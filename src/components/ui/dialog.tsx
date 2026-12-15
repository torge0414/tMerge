import * as React from 'react';
import { Dialog as BaseDialog } from '@base-ui/react/dialog';
import { X } from 'lucide-react';
import { cn } from '../../lib/utils';
import { Button } from './button';

export const Dialog = BaseDialog.Root;

interface DialogContentProps {
  title: string;
  children: React.ReactNode;
  footer?: React.ReactNode;
  className?: string;
  onClose?: () => void;
}

export function DialogContent({
  title,
  children,
  footer,
  className,
  onClose,
}: DialogContentProps) {
  return (
    <BaseDialog.Portal>
      <BaseDialog.Backdrop className="fixed inset-0 z-50 bg-black/55 backdrop-blur-[2px] transition-opacity duration-150 data-[ending-style]:opacity-0 data-[starting-style]:opacity-0" />
      <BaseDialog.Popup
        className={cn(
          'fixed top-1/2 left-1/2 z-50 w-[min(92vw,480px)] -translate-x-1/2 -translate-y-1/2 overflow-hidden rounded-xl border border-border bg-popover text-popover-foreground shadow-2xl transition-all duration-150 outline-none data-[ending-style]:scale-97 data-[ending-style]:opacity-0 data-[starting-style]:scale-97 data-[starting-style]:opacity-0',
          className
        )}
      >
        <div className="flex items-center justify-between border-b border-border px-5 py-4">
          <BaseDialog.Title className="text-base font-semibold tracking-tight text-foreground">
            {title}
          </BaseDialog.Title>
          <BaseDialog.Close
            render={
              <Button
                variant="ghost"
                size="icon-xs"
                aria-label="关闭"
                onClick={onClose}
              />
            }
          >
            <X className="size-3.5" />
          </BaseDialog.Close>
        </div>

        <div className="flex flex-col gap-4 px-5 py-4">{children}</div>

        {footer && (
          <div className="flex items-center justify-end gap-2 border-t border-border bg-muted/40 px-5 py-3">
            {footer}
          </div>
        )}
      </BaseDialog.Popup>
    </BaseDialog.Portal>
  );
}

import { Check, X } from 'lucide-react';
import type { SheetDecision, SheetPresence } from '../types';
import { Badge } from './ui/badge';
import { Button } from './ui/button';

interface InclusionButtonsProps {
  decision: boolean | undefined;
  onDecide: (include: boolean) => void;
  subject: string;
  source?: 'A' | 'B';
  onIncludeMouseEnter?: (el: HTMLElement) => void;
  onIncludeMouseLeave?: () => void;
  suppressIncludeTitle?: boolean;
}

export function InclusionButtons({
  decision,
  onDecide,
  subject,
  source,
  onIncludeMouseEnter,
  onIncludeMouseLeave,
  suppressIncludeTitle = false,
}: InclusionButtonsProps) {
  return (
    <div
      role="group"
      aria-label={subject}
      data-source={source}
      className={
        source
          ? 'source-inclusion-buttons flex items-center gap-1.5'
          : 'flex items-center gap-1.5'
      }
    >
      {([true, false] as const).map((include) => {
        const Icon = include ? Check : X;
        const action = include ? '保留' : '忽略';
        return (
          <Button
            key={action}
            variant="outline"
            size="icon-sm"
            className="inclusion-button"
            data-inclusion={include ? 'include' : 'exclude'}
            aria-label={action}
            aria-pressed={decision === include}
            title={include && suppressIncludeTitle ? undefined : action + subject}
            onClick={() => onDecide(include)}
            onMouseEnter={
              include && onIncludeMouseEnter
                ? (e) => onIncludeMouseEnter(e.currentTarget)
                : undefined
            }
            onMouseLeave={include && onIncludeMouseLeave ? onIncludeMouseLeave : undefined}
          >
            <Icon aria-hidden="true" className="size-4.5" strokeWidth={2.5} />
          </Button>
        );
      })}
    </div>
  );
}

export function ExclusiveSheetBadge({
  presence,
  decision,
}: {
  presence: Exclude<SheetPresence, 'both'>;
  decision: SheetDecision;
}) {
  const isA = presence === 'only-a';
  return (
    <Badge variant={isA ? 'info' : 'purple'}>
      {decision === 'include' && <Check aria-label="保留" className="size-3.5" strokeWidth={2.5} />}
      {decision === 'exclude' && <X aria-label="忽略" className="size-3.5" strokeWidth={2.5} />}
      {isA ? '仅A' : '仅B'}
    </Badge>
  );
}

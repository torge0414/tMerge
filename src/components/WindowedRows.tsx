import {
  Fragment,
  memo,
  useCallback,
  useEffect,
  useImperativeHandle,
  useLayoutEffect,
  useRef,
  useState,
  type ReactElement,
  type Ref,
  type RefObject,
} from 'react';
import {
  defaultRangeExtractor,
  useVirtualizer,
  type Range as RowRange,
} from '@tanstack/react-virtual';
import type { DiffRow } from '../types';

export const WINDOW_THRESHOLD = 70;

export interface RowWindow {
  position: (offset: number, anchorY: number) => void;
  reveal: (id: string, onReady: () => void) => void;
}

type Measure = (node: HTMLTableRowElement | null) => void;
type Renderer = (row: DiffRow, index: number, measure?: Measure) => ReactElement;
interface Props {
  ref: Ref<RowWindow>;
  rows: DiffRow[];
  container: RefObject<HTMLDivElement | null>;
  header: RefObject<HTMLTableSectionElement | null>;
  zoom: number;
  columns: number;
  children: Renderer;
}

// Scrolling reuses the rows that are still on screen, including their ref callbacks.
const MountedRow = memo(function MountedRow({
  row,
  index,
  render,
  measure,
}: {
  row: DiffRow;
  index: number;
  render: Renderer;
  measure: Measure;
}) {
  return render(row, index, measure);
});

function Spacer({ height, columns }: { height: number; columns: number }) {
  if (height <= 0) return null;
  return (
    <tr aria-hidden="true">
      <td colSpan={columns} style={{ height, padding: 0, border: 0 }} />
    </tr>
  );
}

// A native selection loses its text when the browser removes either endpoint.
// Keep the selected rows, without rendering the gap if the user scrolls away.
function useSelectionRange(container: Props['container'], rows: DiffRow[]) {
  const [selection, setSelection] = useState<{
    start: number;
    end: number;
    rows: DiffRow[];
  } | null>(null);
  useEffect(() => {
    const indexOf = (node: Node | null) => {
      if (!node || !container.current?.contains(node)) return;
      const element = node instanceof Element ? node : node.parentElement;
      const row = element?.closest<HTMLTableRowElement>('tr[data-index]');
      if (row) return Number(row.dataset.index);
    };
    const update = () => {
      const current = document.getSelection();
      const anchor = current && !current.isCollapsed ? indexOf(current.anchorNode) : undefined;
      const focus = current && !current.isCollapsed ? indexOf(current.focusNode) : undefined;
      if (anchor === undefined && focus === undefined) {
        setSelection(null);
        return;
      }
      const start = Math.min(anchor ?? Infinity, focus ?? Infinity);
      const end = Math.max(anchor ?? -1, focus ?? -1);
      setSelection((prev) =>
        prev?.rows === rows && prev.start === start && prev.end === end
          ? prev
          : { start, end, rows }
      );
    };
    document.addEventListener('selectionchange', update);
    return () => document.removeEventListener('selectionchange', update);
  }, [container, rows]);
  return useCallback(
    (range: RowRange) => {
      const indices = defaultRangeExtractor(range);
      if (!selection || selection.rows !== rows) return indices;
      const first = indices[0];
      const last = indices[indices.length - 1];
      const before: number[] = [];
      for (let i = selection.start; i < first && i <= selection.end; i++) before.push(i);
      for (let i = Math.max(selection.start, last + 1); i <= selection.end; i++) indices.push(i);
      return before.concat(indices);
    },
    [rows, selection]
  );
}

export function WindowedRows({ ref, rows, container, header, zoom, columns, children }: Props) {
  const [headerHeight, setHeaderHeight] = useState(0);
  const sizes = useRef(new WeakMap<DiffRow, number>());
  const getKey = useCallback((index: number) => rows[index].id, [rows]);
  const rangeExtractor = useSelectionRange(container, rows);
  const view = useVirtualizer<HTMLDivElement, HTMLTableRowElement, string>({
    count: rows.length,
    getScrollElement: () => container.current,
    getItemKey: getKey,
    rangeExtractor,
    overscan: 6,
    paddingStart: headerHeight,
    scrollPaddingStart: headerHeight,
    initialRect: { width: 0, height: 800 },
    estimateSize: (index) => {
      const row = rows[index];
      return (
        zoom *
        (sizes.current.get(row) ??
          (row.status === 'same' ? 46 : row.status === 'conflict' ? 118 : 82))
      );
    },
    measureElement: (el) => {
      // CSS zoom scales the table, while the scroller reports physical CSS pixels.
      const height = el.getBoundingClientRect().height;
      const row = rows[Number(el.dataset.index)];
      if (row && height) sizes.current.set(row, height / zoom);
      return height;
    },
  });
  useLayoutEffect(() => {
    const head = header.current;
    if (!head) return;
    const update = () => setHeaderHeight(head.getBoundingClientRect().height);
    update();
    const observer = new ResizeObserver(update);
    observer.observe(head);
    return () => observer.disconnect();
  }, [header, zoom]);
  // Save the row and fractional offset under the pointer before invalidating
  // heights. Scaling only scrollTop drifts as wrapped rows get measured.
  const previous = useRef<{ id: string; start: number; size: number }[]>([]);
  const lastZoom = useRef(zoom);
  useLayoutEffect(() => {
    if (lastZoom.current === zoom) return;
    lastZoom.current = zoom;
    const top = view.scrollOffset ?? 0;
    previous.current = view
      .getVirtualItems()
      .map((item) => ({ id: item.key, start: item.start - top, size: item.size }));
    view.measure();
  }, [view, zoom]);
  useImperativeHandle(
    ref,
    () => ({
      position(offset, anchorY) {
        const anchor = previous.current.find(
          (item) => item.start <= anchorY && item.start + item.size > anchorY
        );
        previous.current = [];
        const align = () => {
          if (!anchor || !container.current) return;
          const row = view.elementsCache.get(anchor.id);
          if (!row?.isConnected) return;
          const rect = row.getBoundingClientRect();
          const y = rect.top - container.current.getBoundingClientRect().top;
          const delta = y + ((anchorY - anchor.start) * rect.height) / anchor.size - anchorY;
          if (Math.abs(delta) > 1)
            view.scrollToOffset(container.current.scrollTop + delta, { align: 'start' });
        };
        view.scrollToOffset(offset, {
          align: 'start',
          onSettled: (reached) => {
            if (reached) align();
          },
        });
      },
      reveal(id, onReady) {
        const index = rows.findIndex((row) => row.id === id);
        if (index < 0) return;
        view.scrollToIndex(index, {
          align: 'center',
          onSettled: (reached) => {
            if (reached) onReady();
          },
        });
      },
    }),
    [rows, view, container]
  );

  const items = view.getVirtualItems();
  const bottom = view.getTotalSize() - (items.at(-1)?.end ?? headerHeight);
  return (
    <>
      {items.map((item, i) => (
        <Fragment key={item.key}>
          {items[i - 1]?.index !== item.index - 1 && (
            <Spacer
              height={(item.start - (items[i - 1]?.end ?? headerHeight)) / zoom}
              columns={columns}
            />
          )}
          <MountedRow
            row={rows[item.index]}
            index={item.index}
            render={children}
            measure={view.measureElement}
          />
        </Fragment>
      ))}
      <Spacer height={bottom / zoom} columns={columns} />
    </>
  );
}

export function TableRows(props: Props) {
  return props.rows.length > WINDOW_THRESHOLD ? (
    <WindowedRows {...props} />
  ) : (
    <>{props.rows.map((row, i) => props.children(row, i))}</>
  );
}

import {
  equalTargetSnapshots,
  parseSheetSnapshot,
  readTargetSnapshot,
  type TargetSnapshotState,
} from './excelEngine.ts';
import type {
  ParsedSheet,
  ParsedWorkbook,
  SvnBlameResult,
  SvnBlameTarget,
  SvnFileHistory,
} from '../types';

export const SVN_HISTORY_LIMIT = 100;

const GALLOP_INDICES = [1, 2, 4, 8, 16, 32, 64] as const;

export function getGallopProbeRevisions(history: SvnFileHistory): (number | 'BASE')[] {
  if (!history.available) return [];
  const revisions = history.revisions ?? [];
  const out: (number | 'BASE')[] = [];
  if (history.locallyModified && revisions.length > 0) {
    out.push('BASE');
  }
  const seen = new Set<number>();
  for (const idx of GALLOP_INDICES) {
    if (idx < revisions.length && !seen.has(idx)) {
      seen.add(idx);
      out.push(revisions[idx].revision);
    }
  }
  const last = revisions.length - 1;
  if (last >= 1 && !seen.has(last)) {
    out.push(revisions[last].revision);
  }
  return out;
}

export type RevisionFetchResult =
  | { ok: true; buffer: ArrayBuffer }
  | { ok: false; notFound?: boolean; error: string };

export type RevisionFetcher = (revision: number | 'BASE') => Promise<RevisionFetchResult>;

export function makeSvnTargetCacheKey(target: SvnBlameTarget): string {
  if (target.kind === 'cell' || target.kind === 'cell-comment') {
    return JSON.stringify([target.kind, target.sheetName, target.rowId, target.colKey]);
  }
  if (target.kind === 'row') {
    return JSON.stringify([target.kind, target.sheetName, target.rowId]);
  }
  if (target.kind === 'sheet') {
    return JSON.stringify([target.kind, target.sheetName]);
  }
  return JSON.stringify([target.kind, target.sheetName, target.colKey]);
}

export function formatSvnDate(iso: string): string {
  if (!iso) return '';
  const d = new Date(iso);
  if (Number.isNaN(d.getTime())) return iso;
  const y = d.getFullYear();
  const m = String(d.getMonth() + 1).padStart(2, '0');
  const day = String(d.getDate()).padStart(2, '0');
  const hh = String(d.getHours()).padStart(2, '0');
  const mm = String(d.getMinutes()).padStart(2, '0');
  return `${y}-${m}-${day} ${hh}:${mm}`;
}

export interface SvnBlameResolver {
  readonly available: boolean;
  readonly history: SvnFileHistory;
  getCached: (target: SvnBlameTarget) => SvnBlameResult | undefined;
  resolve: (target: SvnBlameTarget) => Promise<SvnBlameResult>;
}

export function createSvnBlameResolver(
  history: SvnFileHistory,
  workbook: ParsedWorkbook,
  fetchRevision: RevisionFetcher,
  prefetchRevisions?: (revs: (number | 'BASE')[]) => void
): SvnBlameResolver {
  const revisions = history.revisions ?? [];
  const limit = history.limit ?? SVN_HISTORY_LIMIT;

  // Cache raw revision buffers by revKey ("BASE" or String(rev))
  const revBuffers = new Map<string, Promise<RevisionFetchResult>>();
  // Cache parsed sheet snapshots by `${revKey}\0${sheetName}`
  const parsedSheets = new Map<string, ParsedSheet | null>();
  // Cache finalized (non-error) blame results by target key
  const resultCache = new Map<string, SvnBlameResult>();
  // Deduplicate concurrent blame requests for the same target
  const inflight = new Map<string, Promise<SvnBlameResult>>();

  function fetchBuffer(rev: number | 'BASE'): Promise<RevisionFetchResult> {
    const key = String(rev);
    let p = revBuffers.get(key);
    if (!p) {
      p = fetchRevision(rev).then((res) => {
        // Don't permanently cache transient errors
        if (!res.ok && !res.notFound) {
          revBuffers.delete(key);
        }
        return res;
      });
      revBuffers.set(key, p);
    }
    return p;
  }

  async function loadSheetAt(
    rev: number | 'BASE',
    sheetName: string
  ): Promise<{ ok: true; sheet: ParsedSheet | null } | { ok: false; error: string }> {
    const sheetKey = `${rev}\0${sheetName}`;
    if (parsedSheets.has(sheetKey)) {
      return { ok: true, sheet: parsedSheets.get(sheetKey) ?? null };
    }
    const fetched = await fetchBuffer(rev);
    if (!fetched.ok) {
      if (fetched.notFound) {
        parsedSheets.set(sheetKey, null);
        return { ok: true, sheet: null };
      }
      return { ok: false, error: fetched.error };
    }
    try {
      const sheet = parseSheetSnapshot(fetched.buffer, workbook.fileName, sheetName);
      parsedSheets.set(sheetKey, sheet);
      return { ok: true, sheet };
    } catch (err) {
      return {
        ok: false,
        error: err instanceof Error ? err.message : '解析历史版本失败',
      };
    }
  }

  async function computeBlame(target: SvnBlameTarget): Promise<SvnBlameResult> {
    if (!history.available) {
      return { status: 'error', message: '非 SVN 工作副本' };
    }

    const currentSheet = workbook.sheets[target.sheetName] ?? null;
    const currentState: TargetSnapshotState = readTargetSnapshot(currentSheet, target);

    // Step 1: Check whether this specific target has uncommitted local changes against BASE
    if (history.locallyModified) {
      if (revisions.length === 0) {
        return { status: 'uncommitted' };
      }
      const baseRes = await loadSheetAt('BASE', target.sheetName);
      if (baseRes.ok) {
        const baseState = readTargetSnapshot(baseRes.sheet, target);
        if (!equalTargetSnapshots(currentState, baseState)) {
          return { status: 'uncommitted', baseCommit: revisions[0] };
        }
      }
    }

    if (revisions.length === 0) {
      return {
        status: 'error',
        message: history.logError || '未获取到 SVN 提交历史',
      };
    }

    if (revisions.length === 1) {
      return { status: 'found', commit: revisions[0] };
    }

    const matchesAt = async (
      idx: number
    ): Promise<{ ok: true; matches: boolean } | { ok: false; error: string }> => {
      const rev = revisions[idx].revision;
      const loaded = await loadSheetAt(rev, target.sheetName);
      if (!loaded.ok) return loaded;
      const state = readTargetSnapshot(loaded.sheet, target);
      return { ok: true, matches: equalTargetSnapshots(currentState, state) };
    };

    // Step 2: Exponential gallop from newest (0) to oldest, then binary search
    let lo = 0;
    let hi = -1;
    const probes = [1, 2, 4, 8, 16, 32, 64, revisions.length - 1];
    let prevProbe = 0;

    for (const idx of probes) {
      if (idx <= prevProbe || idx >= revisions.length) continue;
      prevProbe = idx;
      const m = await matchesAt(idx);
      if (!m.ok) return { status: 'error', message: m.error };
      if (m.matches) {
        lo = idx;
      } else {
        hi = idx;
        break;
      }
    }

    if (hi === -1) {
      const oldest = revisions[revisions.length - 1];
      if (revisions.length >= limit) {
        return { status: 'older-than-limit', limit, oldestChecked: oldest };
      }
      return { status: 'found', commit: oldest };
    }

    while (lo + 1 < hi) {
      const mid = (lo + hi) >> 1;
      if (prefetchRevisions && hi - lo >= 4) {
        const nextRevs: number[] = [];
        const leftMid = (lo + mid) >> 1;
        const rightMid = (mid + hi) >> 1;
        if (leftMid > lo && leftMid < mid) nextRevs.push(revisions[leftMid].revision);
        if (rightMid > mid && rightMid < hi) nextRevs.push(revisions[rightMid].revision);
        if (nextRevs.length) prefetchRevisions(nextRevs);
      }
      const m = await matchesAt(mid);
      if (!m.ok) return { status: 'error', message: m.error };
      if (m.matches) lo = mid;
      else hi = mid;
    }

    return { status: 'found', commit: revisions[lo] };
  }

  return {
    available: Boolean(history.available),
    history,
    getCached(target) {
      return resultCache.get(makeSvnTargetCacheKey(target));
    },
    resolve(target) {
      const key = makeSvnTargetCacheKey(target);
      const cached = resultCache.get(key);
      if (cached) return Promise.resolve(cached);
      let p = inflight.get(key);
      if (!p) {
        p = computeBlame(target)
          .then((res) => {
            if (res.status !== 'error') {
              resultCache.set(key, res);
            }
            return res;
          })
          .finally(() => {
            inflight.delete(key);
          });
        inflight.set(key, p);
      }
      return p;
    },
  };
}

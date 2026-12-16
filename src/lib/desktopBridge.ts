import type { SvnFileHistory } from '../types';

export interface NativePickedFile {
  canceled?: boolean;
  name?: string;
  path?: string;
  size?: number;
  base64?: string;
  error?: string;
}

export interface NativeSaveResult {
  canceled?: boolean;
  path?: string;
  error?: string;
}

export interface NativeSvnCatResult {
  ok: boolean;
  base64?: string;
  notFound?: boolean;
  error?: string;
}

export interface AppUpdateInfo {
  hasUpdate: boolean;
  currentVersion?: string;
  latestVersion?: string;
  downloadUrl?: string;
  assetSize?: number;
  releaseUrl?: string;
  notes?: string;
}

export interface AppUpdateStatus {
  status: 'idle' | 'downloading' | 'installing' | 'done_dev' | 'error';
  downloaded: number;
  total: number;
  percent: number;
  version: string;
  error: string;
  devPath?: string;
}

interface PyWebViewApi {
  pick_excel_file: (title: string, slot: 'A' | 'B') => Promise<NativePickedFile>;
  save_excel_file: (defaultName: string, base64Data: string) => Promise<NativeSaveResult>;
  open_path: (filePath: string) => Promise<{ ok: boolean }>;
  open_url?: (url: string) => Promise<{ ok: boolean }>;
  reveal_in_explorer: (filePath: string) => Promise<{ ok: boolean }>;
  set_window_theme: (theme: 'dark' | 'light') => Promise<{ ok: boolean }>;
  check_for_update?: () => Promise<AppUpdateInfo>;
  start_update?: () => Promise<{ ok: boolean; alreadyRunning?: boolean; error?: string }>;
  get_update_status?: () => Promise<AppUpdateStatus>;
  svn_get_file_history?: (filePath: string, limit?: number) => Promise<SvnFileHistory>;
  svn_cat_revision?: (
    filePath: string,
    revision: number | 'BASE'
  ) => Promise<NativeSvnCatResult>;
  svn_prefetch_revisions?: (
    filePath: string,
    revisions: (number | 'BASE')[]
  ) => Promise<{ ok: boolean; scheduled: number }>;
}

declare global {
  interface Window {
    pywebview?: {
      api?: PyWebViewApi;
    };
  }
}

export function isDesktopApp(): boolean {
  return typeof window.pywebview?.api?.pick_excel_file === 'function';
}

export function canCheckForUpdate(): boolean {
  return typeof window.pywebview?.api?.check_for_update === 'function';
}

export function base64ToArrayBuffer(base64: string): ArrayBuffer {
  // Recent WebView2 builds can decode directly into the target buffer.
  const codec = Uint8Array as typeof Uint8Array & {
    fromBase64?: (s: string) => Uint8Array<ArrayBuffer>;
  };
  if (codec.fromBase64) return codec.fromBase64(base64).buffer;
  const binary = window.atob(base64);
  const len = binary.length;
  const bytes = new Uint8Array(len);
  for (let i = 0; i < len; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  return bytes.buffer;
}

export function uint8ArrayToBase64(bytes: Uint8Array): string {
  const codec = bytes as Uint8Array & { toBase64?: () => string };
  if (codec.toBase64) return codec.toBase64();
  const chunkSize = 0x8000;
  let binary = '';
  for (let i = 0; i < bytes.length; i += chunkSize) {
    const sub = bytes.subarray(i, i + chunkSize);
    binary += String.fromCharCode(...sub);
  }
  return window.btoa(binary);
}

export async function nativePickExcelFile(
  title: string,
  slot: 'A' | 'B'
): Promise<NativePickedFile | null> {
  if (!window.pywebview?.api?.pick_excel_file) return null;
  return window.pywebview.api.pick_excel_file(title, slot);
}

export async function nativeSaveExcelFile(
  defaultName: string,
  bytes: Uint8Array
): Promise<NativeSaveResult | null> {
  if (!window.pywebview?.api?.save_excel_file) return null;
  const b64 = uint8ArrayToBase64(bytes);
  return window.pywebview.api.save_excel_file(defaultName, b64);
}

export async function nativeOpenPath(filePath: string): Promise<void> {
  await window.pywebview?.api?.open_path(filePath);
}

export async function nativeRevealInExplorer(filePath: string): Promise<void> {
  await window.pywebview?.api?.reveal_in_explorer(filePath);
}

export async function nativeSetWindowTheme(theme: 'dark' | 'light'): Promise<void> {
  try {
    await window.pywebview?.api?.set_window_theme(theme);
  } catch {
    // Ignore in browser dev mode
  }
}

export async function nativeSvnGetFileHistory(
  filePath: string,
  limit = 100
): Promise<SvnFileHistory> {
  try {
    const res = await window.pywebview?.api?.svn_get_file_history?.(filePath, limit);
    if (res && typeof res.available === 'boolean') return res;
  } catch {
    // Ignore when unavailable
  }
  return { available: false };
}

export async function nativeSvnCatRevision(
  filePath: string,
  revision: number | 'BASE'
): Promise<NativeSvnCatResult> {
  try {
    const res = await window.pywebview?.api?.svn_cat_revision?.(filePath, revision);
    if (res && typeof res.ok === 'boolean') return res;
  } catch (err) {
    return { ok: false, error: err instanceof Error ? err.message : String(err) };
  }
  return { ok: false, error: 'SVN 接口不可用' };
}

export function nativeSvnPrefetchRevisions(
  filePath: string,
  revisions: (number | 'BASE')[]
): void {
  if (!revisions.length) return;
  try {
    void window.pywebview?.api?.svn_prefetch_revisions?.(filePath, revisions);
  } catch {
    // Best-effort background warmup
  }
}

export async function nativeCheckForUpdate(): Promise<AppUpdateInfo | null> {
  try {
    const res = await window.pywebview?.api?.check_for_update?.();
    if (res && typeof res.hasUpdate === 'boolean') return res;
  } catch {
    // Silently ignore network/dev-mode errors
  }
  return null;
}

export async function nativeStartUpdate(): Promise<{
  ok: boolean;
  alreadyRunning?: boolean;
  error?: string;
}> {
  try {
    const res = await window.pywebview?.api?.start_update?.();
    if (res && typeof res.ok === 'boolean') return res;
  } catch (err) {
    return { ok: false, error: err instanceof Error ? err.message : String(err) };
  }
  return { ok: false, error: '当前环境不支持自动更新' };
}

export async function nativeGetUpdateStatus(): Promise<AppUpdateStatus | null> {
  try {
    const res = await window.pywebview?.api?.get_update_status?.();
    if (res && typeof res.status === 'string') return res;
  } catch {
    // Ignore
  }
  return null;
}

export async function nativeOpenUrl(url: string): Promise<void> {
  try {
    if (window.pywebview?.api?.open_url) {
      await window.pywebview.api.open_url(url);
      return;
    }
    window.open(url, '_blank', 'noopener,noreferrer');
  } catch {
    // Ignore
  }
}

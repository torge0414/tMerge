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

interface PyWebViewApi {
  pick_excel_file: (title: string, slot: 'A' | 'B') => Promise<NativePickedFile>;
  save_excel_file: (defaultName: string, base64Data: string) => Promise<NativeSaveResult>;
  open_path: (filePath: string) => Promise<{ ok: boolean }>;
  reveal_in_explorer: (filePath: string) => Promise<{ ok: boolean }>;
  set_window_theme: (theme: 'dark' | 'light') => Promise<{ ok: boolean }>;
}

declare global {
  interface Window {
    pywebview?: {
      api?: PyWebViewApi;
    };
  }
}

export function isDesktopApp(): boolean {
  return Boolean(window.pywebview?.api);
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

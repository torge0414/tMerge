import React from 'react';
import { ArrowDownToLine, ExternalLink, Loader2, RefreshCw } from 'lucide-react';
import type { AppUpdateInfo, AppUpdateStatus } from '../lib/desktopBridge';
import { cn } from '../lib/utils';
import { Button } from './ui/button';
import { Dialog, DialogContent } from './ui/dialog';

function formatBytes(bytes: number): string {
  if (!bytes || bytes <= 0) return '0 MB';
  const mb = bytes / (1024 * 1024);
  return `${mb.toFixed(1)} MB`;
}

interface UpdateButtonProps {
  updateInfo: AppUpdateInfo | null;
  updateStatus: AppUpdateStatus | null;
  compact?: boolean;
  onClick: () => void;
}

export const UpdateButton: React.FC<UpdateButtonProps> = ({
  updateInfo,
  updateStatus,
  compact = false,
  onClick,
}) => {
  if (!updateInfo?.hasUpdate) return null;

  const isBusy =
    updateStatus?.status === 'downloading' || updateStatus?.status === 'installing';
  const version = updateInfo.latestVersion || '';

  return (
    <button
      type="button"
      onClick={onClick}
      title={
        isBusy
          ? `正在更新 ${version}（点击查看进度）`
          : `发现新版本 ${version}，点击下载更新并重启`
      }
      className={cn(
        'inline-flex cursor-pointer items-center gap-1.5 rounded-md border border-[var(--diff-add-border)] bg-[var(--diff-add-bg)] font-semibold text-[var(--diff-add)] transition-colors hover:brightness-110 outline-none',
        compact ? 'h-6 px-2 text-[11px]' : 'h-7 px-2.5 text-xs'
      )}
    >
      {isBusy ? (
        <Loader2 className="size-3.5 shrink-0 animate-spin" />
      ) : (
        <ArrowDownToLine className="size-3.5 shrink-0" />
      )}
      <span className="tabular-nums">
        {updateStatus?.status === 'installing'
          ? '重启中'
          : updateStatus?.status === 'downloading'
            ? `${updateStatus.percent}%`
            : version
              ? `更新 ${version}`
              : '有更新'}
      </span>
    </button>
  );
};

interface UpdateProgressDialogProps {
  open: boolean;
  updateInfo: AppUpdateInfo | null;
  updateStatus: AppUpdateStatus | null;
  onClose: () => void;
  onRetry: () => void;
  onOpenReleasePage: (url: string) => void;
}

export const UpdateProgressDialog: React.FC<UpdateProgressDialogProps> = ({
  open,
  updateInfo,
  updateStatus,
  onClose,
  onRetry,
  onOpenReleasePage,
}) => {
  if (!updateInfo?.hasUpdate) return null;

  const status = updateStatus?.status ?? 'downloading';
  const pct = updateStatus?.percent ?? 0;
  const downloaded = updateStatus?.downloaded ?? 0;
  const total = updateStatus?.total || updateInfo.assetSize || 0;
  const isInstalling = status === 'installing';
  const isError = status === 'error';
  const isDoneDev = status === 'done_dev';
  const canDismiss = !isInstalling;

  return (
    <Dialog
      open={open}
      onOpenChange={(next) => {
        if (!next && canDismiss) onClose();
      }}
    >
      <DialogContent
        title={isError ? '更新失败' : isDoneDev ? '新版本已下载' : '正在更新 tMerge'}
        onClose={canDismiss ? onClose : undefined}
        footer={
          isError ? (
            <div className="flex items-center gap-2">
              {updateInfo.releaseUrl && (
                <Button
                  variant="outline"
                  size="sm"
                  onClick={() => onOpenReleasePage(updateInfo.releaseUrl!)}
                >
                  <ExternalLink className="size-3.5" />
                  打开发布页
                </Button>
              )}
              <Button size="sm" onClick={onRetry}>
                <RefreshCw className="size-3.5" />
                重试
              </Button>
            </div>
          ) : isDoneDev ? (
            <Button size="sm" onClick={onClose}>
              知道了
            </Button>
          ) : (
            <Button variant="outline" size="sm" disabled={isInstalling} onClick={onClose}>
              后台下载
            </Button>
          )
        }
      >
        <div className="flex flex-col gap-3">
          <div className="flex items-center justify-between text-xs font-medium text-muted-foreground">
            <span>
              v{updateInfo.currentVersion} → {updateInfo.latestVersion}
            </span>
            {!isError && !isDoneDev && (
              <span className="tabular-nums font-semibold text-foreground">
                {isInstalling ? '100%' : `${pct}%`}
              </span>
            )}
          </div>

          {!isError && (
            <div className="h-2 w-full overflow-hidden rounded-full bg-muted">
              <div
                className="h-full rounded-full transition-all duration-150"
                style={{
                  width: `${isInstalling || isDoneDev ? 100 : pct}%`,
                  background: isInstalling || isDoneDev ? 'var(--diff-add)' : 'var(--foreground)',
                }}
              />
            </div>
          )}

          {isError ? (
            <div className="rounded-md border border-destructive/30 bg-destructive/10 px-3 py-2 text-xs leading-relaxed text-destructive">
              {updateStatus?.error || '下载更新包失败，请检查网络连接后重试。'}
            </div>
          ) : isInstalling ? (
            <div className="flex items-center gap-2 text-xs font-medium text-[var(--diff-add)]">
              <Loader2 className="size-3.5 animate-spin" />
              <span>下载完成，正在替换程序并自动重启…</span>
            </div>
          ) : isDoneDev ? (
            <div className="text-xs leading-relaxed text-muted-foreground break-all">
              开发模式下不会覆盖 python.exe，新版本已下载至：{updateStatus?.devPath}
            </div>
          ) : (
            <div className="flex items-center justify-between text-xs text-muted-foreground tabular-nums">
              <span>正在下载 tMerge.exe…</span>
              <span>
                {formatBytes(downloaded)}
                {total > 0 ? ` / ${formatBytes(total)}` : ''}
              </span>
            </div>
          )}
        </div>
      </DialogContent>
    </Dialog>
  );
};

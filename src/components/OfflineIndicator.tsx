import React from 'react';
import { WifiOff } from 'lucide-react';
import { useOnlineStatus } from '../hooks/useOnlineStatus';

export function OfflineIndicator() {
  const isOnline = useOnlineStatus();

  if (isOnline) return null;

  return (
    <div
      role="status"
      aria-live="polite"
      className="no-print fixed bottom-4 left-4 z-40 flex items-center gap-2 rounded-lg border border-amber-200 bg-white px-3.5 py-2.5 text-xs font-medium text-slate-800 shadow-md"
    >
      <WifiOff className="h-4 w-4 text-amber-600 shrink-0" />
      <span>Chế độ ngoại tuyến — Ứng dụng vẫn soạn, lưu cục bộ và xuất Word bình thường.</span>
    </div>
  );
}

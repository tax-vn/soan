import React from 'react';
import { createRoot } from 'react-dom/client';
import { registerSW } from 'virtual:pwa-register';
import App from './App.tsx';
import { FIREBASE_PROJECT_ID, FIRESTORE_DATABASE_ID } from './firebase/config';
import { FirebaseProvider } from './firebase/FirebaseProvider';
import './index.css';

// Đăng ký Service Worker tự cập nhật để hỗ trợ cài đặt PWA & làm việc ngoại tuyến
if ('serviceWorker' in navigator) {
  registerSW({ immediate: true });
}

interface ErrorBoundaryState {
  hasError: boolean;
  message: string;
  upgradeUrl?: string;
}

function formatFriendlyError(rawMessage: string): { message: string; upgradeUrl?: string } {
  let detail = rawMessage || 'Lỗi không xác định';
  try {
    const parsed = JSON.parse(rawMessage) as { error?: string; operationType?: string; path?: string };
    if (parsed && typeof parsed.error === 'string') {
      detail = parsed.error;
    }
  } catch {
    // Not JSON
  }

  if (detail.includes('Quota exceeded')) {
    const isFreeDailyMetric = detail.includes('(free tier database)');
    return {
      message:
        'Đã vượt hạn mức Firestore miễn phí trong ngày (hạn mức sẽ tự đặt lại vào ngày hôm sau theo giờ Thái Bình Dương).',
      upgradeUrl: isFreeDailyMetric
        ? `https://console.firebase.google.com/project/${FIREBASE_PROJECT_ID}/firestore/databases/${FIRESTORE_DATABASE_ID}/data?openUpgradeDialog=true`
        : undefined,
    };
  }

  return { message: detail };
}

class AppErrorBoundary extends React.Component<
  { children: React.ReactNode },
  ErrorBoundaryState
> {
  constructor(props: { children: React.ReactNode }) {
    super(props);
    this.state = { hasError: false, message: '' };
  }

  static getDerivedStateFromError(error: Error): ErrorBoundaryState {
    const formatted = formatFriendlyError(error?.message || 'Lỗi không xác định');
    return { hasError: true, message: formatted.message, upgradeUrl: formatted.upgradeUrl };
  }

  render() {
    if (this.state.hasError) {
      return (
        <div className="min-h-screen bg-[#F8FAFC] flex items-center justify-center p-6">
          <div className="max-w-lg rounded-lg border border-slate-200 bg-white p-6 space-y-3">
            <h1 className="text-base font-semibold text-slate-900">
              Không thể hiển thị ứng dụng
            </h1>
            <p className="text-sm text-slate-600">{this.state.message}</p>
            {this.state.upgradeUrl && (
              <p className="text-xs text-slate-500 break-all">
                Quản lý cơ sở dữ liệu Firebase:{' '}
                <a
                  href={this.state.upgradeUrl}
                  target="_blank"
                  rel="noreferrer"
                  className="text-[#1E3A5F] underline"
                >
                  Mở Firebase Console
                </a>
              </p>
            )}
            <button
              type="button"
              onClick={() => window.location.reload()}
              className="rounded-md bg-[#1E3A5F] px-4 py-2 text-xs font-medium text-white hover:bg-[#162C49] cursor-pointer"
            >
              Tải lại trang
            </button>
          </div>
        </div>
      );
    }
    return this.props.children;
  }
}

createRoot(document.getElementById('root')!).render(
  <AppErrorBoundary>
    <FirebaseProvider>
      <App />
    </FirebaseProvider>
  </AppErrorBoundary>
);

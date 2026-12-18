import React, { useEffect, useState } from 'react';
import {
  CheckCircle2,
  Download,
  Monitor,
  Share,
  Smartphone,
  WifiOff,
  X,
} from 'lucide-react';
import { usePWAInstall } from '../hooks/usePWAInstall';

export function PWAInstallButton() {
  const { isInstallable, isInstalled, isIOS, isInIframe, install } = usePWAInstall();
  const [showGuideModal, setShowGuideModal] = useState(false);

  useEffect(() => {
    if (!showGuideModal) return;
    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key === 'Escape') setShowGuideModal(false);
    };
    window.addEventListener('keydown', handleKeyDown);
    return () => window.removeEventListener('keydown', handleKeyDown);
  }, [showGuideModal]);

  // Ẩn hoàn toàn khi ứng dụng đã được cài và chạy ở chế độ độc lập (standalone)
  if (isInstalled) return null;

  const handleClick = async () => {
    if (isInstallable) {
      await install();
      return;
    }
    setShowGuideModal(true);
  };

  return (
    <>
      <button
        type="button"
        onClick={handleClick}
        title={
          isInstallable
            ? 'Cài đặt Soạn Hồ Sơ ĐKDN như ứng dụng trên máy để dùng ngoại tuyến'
            : 'Hướng dẫn cài đặt ứng dụng web lên máy tính hoặc điện thoại'
        }
        className={`inline-flex items-center gap-1.5 rounded-md border px-3 py-2 text-xs font-medium transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
          isInstallable
            ? 'border-[#1E3A5F] bg-[#1E3A5F]/5 text-[#1E3A5F] hover:bg-[#1E3A5F]/10'
            : 'border-slate-300 bg-white text-slate-700 hover:bg-slate-50'
        }`}
      >
        <Download className="h-3.5 w-3.5 shrink-0" />
        <span>{isInstallable ? 'Cài ứng dụng' : 'Tải ứng dụng'}</span>
      </button>

      {showGuideModal && (
        <div
          className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/45 p-4"
          onClick={() => setShowGuideModal(false)}
          role="dialog"
          aria-modal="true"
          aria-labelledby="pwa-install-modal-title"
        >
          <div
            className="w-full max-w-md rounded-xl border border-slate-200 bg-white shadow-xl overflow-hidden"
            onClick={(e) => e.stopPropagation()}
          >
            {/* Đầu hộp thoại */}
            <div className="flex items-start justify-between gap-4 border-b border-slate-200 px-5 py-4">
              <div className="flex items-center gap-3 min-w-0">
                <img
                  src="./pwa-192x192.png"
                  alt="Biểu tượng Soạn Hồ Sơ ĐKDN"
                  className="h-11 w-11 shrink-0 rounded-lg"
                />
                <div className="min-w-0">
                  <h2
                    id="pwa-install-modal-title"
                    className="font-display text-sm font-semibold text-slate-900"
                  >
                    Cài đặt ứng dụng Soạn Hồ Sơ ĐKDN
                  </h2>
                  <p className="text-xs text-slate-500 mt-0.5">
                    Mở nhanh như phần mềm máy tính, dùng cả khi mất mạng.
                  </p>
                </div>
              </div>
              <button
                type="button"
                onClick={() => setShowGuideModal(false)}
                className="rounded-md p-1 text-slate-400 hover:bg-slate-100 hover:text-slate-700 cursor-pointer"
                aria-label="Đóng hộp thoại"
              >
                <X className="h-4 w-4" />
              </button>
            </div>

            {/* Lợi ích khi cài đặt */}
            <div className="px-5 py-4 space-y-4 text-xs text-slate-600 leading-relaxed">
              <div className="grid grid-cols-1 gap-2 rounded-lg border border-slate-200 bg-slate-50/70 p-3">
                <div className="flex items-center gap-2 text-slate-700">
                  <WifiOff className="h-3.5 w-3.5 text-[#1E3A5F] shrink-0" />
                  <span>Hoạt động ngoại tuyến — không cần Internet khi soạn và xuất Word.</span>
                </div>
                <div className="flex items-center gap-2 text-slate-700">
                  <CheckCircle2 className="h-3.5 w-3.5 text-[#1E3A5F] shrink-0" />
                  <span>Cửa sổ riêng gọn gàng, lưu toàn bộ kho mẫu và hồ sơ cục bộ trên máy.</span>
                </div>
              </div>

              {isIOS ? (
                <div className="space-y-2.5">
                  <div className="flex items-center gap-1.5 font-semibold text-slate-900">
                    <Smartphone className="h-4 w-4 text-[#1E3A5F]" />
                    <span>Hướng dẫn cài trên iPhone / iPad (Safari)</span>
                  </div>
                  <ol className="space-y-2 pl-4 list-decimal text-slate-700">
                    <li>
                      Nhấn biểu tượng{' '}
                      <span className="inline-flex items-center gap-1 font-semibold text-slate-900">
                        <Share className="h-3.5 w-3.5 text-[#1E3A5F]" />
                        Chia sẻ
                      </span>{' '}
                      ở thanh công cụ trình duyệt Safari.
                    </li>
                    <li>
                      Cuộn xuống và chọn{' '}
                      <span className="font-semibold text-slate-900">
                        Thêm vào Màn hình chính
                      </span>
                      .
                    </li>
                    <li>
                      Nhấn <span className="font-semibold text-slate-900">Thêm</span> ở góc
                      trên phải để hoàn tất cài đặt.
                    </li>
                  </ol>
                </div>
              ) : (
                <div className="space-y-3">
                  <div className="space-y-2">
                    <div className="flex items-center gap-1.5 font-semibold text-slate-900">
                      <Monitor className="h-4 w-4 text-[#1E3A5F]" />
                      <span>Trên máy tính (Chrome / Edge / Cốc Cốc)</span>
                    </div>
                    <ol className="space-y-1.5 pl-4 list-decimal text-slate-700">
                      <li>
                        Nhấn biểu tượng{' '}
                        <span className="font-semibold text-slate-900">Cài đặt</span> ở góc
                        phải thanh địa chỉ trình duyệt.
                      </li>
                      <li>
                        Hoặc mở menu <span className="font-semibold text-slate-900">⋮</span> →{' '}
                        <span className="font-semibold text-slate-900">
                          Truyền, lưu và chia sẻ
                        </span>{' '}
                        →{' '}
                        <span className="font-semibold text-slate-900">
                          Cài đặt trang dưới dạng ứng dụng
                        </span>
                        .
                      </li>
                    </ol>
                  </div>

                  <div className="space-y-1.5 border-t border-slate-100 pt-3">
                    <div className="flex items-center gap-1.5 font-semibold text-slate-900">
                      <Smartphone className="h-4 w-4 text-[#1E3A5F]" />
                      <span>Trên điện thoại Android (Chrome)</span>
                    </div>
                    <p className="text-slate-700">
                      Nhấn menu <span className="font-semibold text-slate-900">⋮</span> ở góc
                      trên phải → chọn{' '}
                      <span className="font-semibold text-slate-900">Cài đặt ứng dụng</span>{' '}
                      (hoặc <span className="font-semibold text-slate-900">Thêm vào màn hình chính</span>).
                    </p>
                  </div>
                </div>
              )}

              {isInIframe && (
                <div className="rounded-md border border-amber-200 bg-amber-50 px-3 py-2 text-xs text-amber-900">
                  Trình duyệt không bật hộp thoại cài đặt trực tiếp khi trang đang mở trong khung xem trước. Hãy mở địa chỉ web trực tiếp trên Chrome, Edge hoặc Safari để cài đặt 1 chạm.
                </div>
              )}
            </div>

            {/* Chân hộp thoại */}
            <div className="flex items-center justify-end border-t border-slate-200 bg-slate-50/70 px-5 py-3">
              <button
                type="button"
                onClick={() => setShowGuideModal(false)}
                className="rounded-md bg-[#1E3A5F] px-4 py-1.5 text-xs font-medium text-white hover:bg-[#162C49] cursor-pointer"
              >
                Đã hiểu
              </button>
            </div>
          </div>
        </div>
      )}
    </>
  );
}

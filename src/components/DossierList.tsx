import React, { useMemo, useRef, useState } from 'react';
import {
  Copy,
  Download,
  FilePlus2,
  FolderOpen,
  Search,
  Trash2,
  Upload,
} from 'lucide-react';
import type { HoSoKhachHang } from '../types/dossier';
import {
  formatVietnameseDateShort,
  formatVietnameseNumber,
  TEN_LOAI_HINH,
} from '../utils/vietnamese';
import { triggerBlobDownload } from '../utils/docxEngine';

interface DossierListProps {
  dossiers: HoSoKhachHang[];
  activeDossierId: string;
  onSelect: (id: string) => void;
  onCreateNew: () => void;
  onDuplicate: (hoso: HoSoKhachHang) => void;
  onDelete: (id: string) => void;
  onImportJson: (list: HoSoKhachHang[]) => Promise<void>;
}

export const DossierList: React.FC<DossierListProps> = ({
  dossiers,
  activeDossierId,
  onSelect,
  onCreateNew,
  onDuplicate,
  onDelete,
  onImportJson,
}) => {
  const [query, setQuery] = useState('');
  const [confirmDeleteId, setConfirmDeleteId] = useState<string | null>(null);
  const [statusMsg, setStatusMsg] = useState<string | null>(null);
  const fileInputRef = useRef<HTMLInputElement>(null);

  const filtered = useMemo(() => {
    const q = query.trim().toLowerCase();
    if (!q) return dossiers;
    return dossiers.filter(
      (d) =>
        d.doanh_nghiep.ten_cong_ty.toLowerCase().includes(q) ||
        d.doanh_nghiep.ten_viet_tat.toLowerCase().includes(q) ||
        d.doanh_nghiep.ma_so_doanh_nghiep.toLowerCase().includes(q) ||
        d.ghi_chu_noi_bo.toLowerCase().includes(q)
    );
  }, [dossiers, query]);

  const handleBackupExport = () => {
    const json = JSON.stringify(dossiers, null, 2);
    const blob = new Blob([json], { type: 'application/json;charset=utf-8' });
    const dateStr = new Date().toISOString().slice(0, 10);
    triggerBlobDownload(blob, `SaoLuu_HoSoDKDN_${dateStr}.json`);
    setStatusMsg(`Đã tải file sao lưu cục bộ gồm ${dossiers.length} hồ sơ khách hàng.`);
  };

  const handleBackupImport = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const text = await file.text();
      const parsed = JSON.parse(text);
      const list: HoSoKhachHang[] = Array.isArray(parsed) ? parsed : [parsed];
      const valid = list.filter((item) => item && item.id && item.doanh_nghiep);
      if (valid.length === 0) {
        setStatusMsg('File JSON không đúng định dạng sao lưu hồ sơ.');
        return;
      }
      await onImportJson(valid);
      setStatusMsg(`Đã khôi phục ${valid.length} hồ sơ từ file sao lưu cục bộ.`);
    } catch {
      setStatusMsg('Không thể đọc file sao lưu JSON.');
    } finally {
      e.target.value = '';
    }
  };

  return (
    <div className="space-y-6">
      <div className="flex flex-wrap items-start justify-between gap-4">
        <div>
          <h2 className="text-xl font-semibold text-slate-900">
            Kho hồ sơ khách hàng (Lưu cục bộ trên máy)
          </h2>
          <p className="mt-1 text-sm text-slate-500">
            Mở lại để chỉnh sửa, dùng làm cơ sở cho hồ sơ thay đổi sau này hoặc nhân bản nhanh sang khách hàng mới. Toàn bộ CCCD và địa chỉ chỉ lưu trên trình duyệt của bạn.
          </p>
        </div>
        <div className="flex flex-wrap items-center gap-2 shrink-0">
          <button
            type="button"
            onClick={handleBackupExport}
            className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3.5 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap cursor-pointer"
          >
            <Download className="h-3.5 w-3.5" />
            Sao lưu JSON
          </button>
          <button
            type="button"
            onClick={() => fileInputRef.current?.click()}
            className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3.5 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap cursor-pointer"
          >
            <Upload className="h-3.5 w-3.5" />
            Khôi phục JSON
          </button>
          <input
            ref={fileInputRef}
            type="file"
            accept=".json"
            className="hidden"
            onChange={handleBackupImport}
          />
          <button
            type="button"
            onClick={onCreateNew}
            className="inline-flex items-center gap-1.5 rounded-md bg-[#1E3A5F] px-4 py-2 text-xs font-medium text-white hover:bg-[#162C49] whitespace-nowrap cursor-pointer"
          >
            <FilePlus2 className="h-3.5 w-3.5" />
            Tạo hồ sơ mới
          </button>
        </div>
      </div>

      {statusMsg && (
        <div className="rounded-md border border-slate-200 bg-slate-50 px-4 py-2.5 text-sm text-slate-700 flex items-center justify-between">
          <span>{statusMsg}</span>
          <button
            type="button"
            onClick={() => setStatusMsg(null)}
            className="text-xs text-slate-500 hover:text-slate-900 cursor-pointer"
          >
            Đóng
          </button>
        </div>
      )}

      <div className="relative max-w-md">
        <Search className="pointer-events-none absolute left-3 top-2.5 h-4 w-4 text-slate-400" />
        <input
          type="text"
          className="w-full rounded-md border border-slate-300 bg-white pl-9 pr-3 py-2 text-sm text-slate-900 placeholder:text-slate-400 focus:border-[#1E3A5F] focus:outline-none"
          placeholder="Tìm theo tên công ty, tên viết tắt, mã số DN..."
          value={query}
          onChange={(e) => setQuery(e.target.value)}
        />
      </div>

      <div className="overflow-x-auto rounded-lg border border-slate-200 bg-white">
        <table className="w-full text-left text-sm">
          <thead className="border-b border-slate-200 bg-slate-50 text-xs font-semibold text-slate-600">
            <tr>
              <th className="px-4 py-3">Doanh nghiệp</th>
              <th className="px-4 py-3">Loại hình</th>
              <th className="px-4 py-3 text-right">Vốn điều lệ (VNĐ)</th>
              <th className="px-4 py-3 text-center">Thành viên</th>
              <th className="px-4 py-3">Cập nhật</th>
              <th className="px-4 py-3 text-right">Thao tác</th>
            </tr>
          </thead>
          <tbody className="divide-y divide-slate-200">
            {filtered.length === 0 ? (
              <tr>
                <td colSpan={6} className="px-4 py-10 text-center text-slate-500">
                  Không tìm thấy hồ sơ nào phù hợp.
                </td>
              </tr>
            ) : (
              filtered.map((item) => {
                const isActive = item.id === activeDossierId;
                return (
                  <tr
                    key={item.id}
                    className={`transition-colors ${
                      isActive ? 'bg-slate-50/90' : 'hover:bg-slate-50/50'
                    }`}
                  >
                    <td className="px-4 py-3">
                      <div className="font-semibold text-slate-900">
                        {item.doanh_nghiep.ten_cong_ty || item.ten_hien_thi}
                      </div>
                      <div className="mt-0.5 text-xs text-slate-500">
                        {item.doanh_nghiep.ten_viet_tat || 'Chưa có tên viết tắt'}
                        {' · '}
                        {item.doanh_nghiep.tinh_thanh_pho}
                        {isActive && ' · Đang mở'}
                      </div>
                    </td>
                    <td className="px-4 py-3 text-slate-700">
                      {TEN_LOAI_HINH[item.doanh_nghiep.loai_hinh]}
                    </td>
                    <td className="px-4 py-3 text-right font-mono tabular-nums text-slate-900">
                      {formatVietnameseNumber(item.von.von_dieu_le)}
                    </td>
                    <td className="px-4 py-3 text-center font-mono tabular-nums text-slate-700">
                      {item.thanh_vien.length}
                    </td>
                    <td className="px-4 py-3 font-mono text-xs tabular-nums text-slate-500">
                      {formatVietnameseDateShort(item.ngay_cap_nhat.slice(0, 10))}
                    </td>
                    <td className="px-4 py-3">
                      <div className="flex items-center justify-end gap-2">
                        <button
                          type="button"
                          onClick={() => onSelect(item.id)}
                          className="inline-flex items-center gap-1 rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap cursor-pointer"
                        >
                          <FolderOpen className="h-3.5 w-3.5" />
                          Mở soạn
                        </button>
                        <button
                          type="button"
                          onClick={() => onDuplicate(item)}
                          className="inline-flex items-center gap-1 rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap cursor-pointer"
                          title="Nhân bản hồ sơ sang khách hàng mới"
                        >
                          <Copy className="h-3.5 w-3.5" />
                          Nhân bản
                        </button>
                        {confirmDeleteId === item.id ? (
                          <button
                            type="button"
                            onClick={() => {
                              onDelete(item.id);
                              setConfirmDeleteId(null);
                            }}
                            className="rounded-md bg-red-700 px-2.5 py-1.5 text-xs font-medium text-white hover:bg-red-800 whitespace-nowrap cursor-pointer"
                          >
                            Xác nhận xóa
                          </button>
                        ) : (
                          <button
                            type="button"
                            disabled={dossiers.length <= 1}
                            onClick={() => setConfirmDeleteId(item.id)}
                            className="p-1.5 text-slate-400 hover:text-red-700 disabled:opacity-30 cursor-pointer"
                            title="Xóa hồ sơ"
                          >
                            <Trash2 className="h-4 w-4" />
                          </button>
                        )}
                      </div>
                    </td>
                  </tr>
                );
              })
            )}
          </tbody>
        </table>
      </div>
    </div>
  );
};

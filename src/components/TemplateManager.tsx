import React, { useMemo, useRef, useState } from 'react';
import {
  Archive,
  CheckCircle2,
  Download,
  FileUp,
  RotateCcw,
  Trash2,
} from 'lucide-react';
import type { BieuMauWord, LoaiHinhDoanhNghiep, NhomBieuMau } from '../types/dossier';
import { inspectDocxTemplate, triggerBlobDownload } from '../utils/docxEngine';
import {
  formatVietnameseDateShort,
  sanitizeFilePrefix,
  TEN_LOAI_HINH,
  TEN_NHOM_BIEU_MAU,
} from '../utils/vietnamese';

interface TemplateManagerProps {
  templates: BieuMauWord[];
  onSaveTemplate: (tpl: BieuMauWord) => Promise<void>;
  onDeleteTemplate: (id: string) => Promise<void>;
  onRestoreDefaults: () => Promise<void>;
}

const inputCls =
  'w-full rounded-md border border-slate-300 bg-white px-3 py-2 text-sm text-slate-900 placeholder:text-slate-400 focus:border-[#1E3A5F] focus:outline-none focus:ring-2 focus:ring-[#1E3A5F]/15';

export const TemplateManager: React.FC<TemplateManagerProps> = ({
  templates,
  onSaveTemplate,
  onDeleteTemplate,
  onRestoreDefaults,
}) => {
  const [filterStatus, setFilterStatus] = useState<'ALL' | 'HIEU_LUC' | 'HET_HIEU_LUC'>('HIEU_LUC');
  const [uploadError, setUploadError] = useState<string | null>(null);
  const [uploadSuccess, setUploadSuccess] = useState<string | null>(null);

  // Form trạng thái khi tải file Word mẫu mới
  const [pendingFile, setPendingFile] = useState<{
    name: string;
    buffer: ArrayBuffer;
    fields: string[];
    loops: string[];
    customFields: string[];
  } | null>(null);
  const [tenBieuMau, setTenBieuMau] = useState('');
  const [nhom, setNhom] = useState<NhomBieuMau>('GIAY_DE_NGHI');
  const [hauToFile, setHauToFile] = useState('GiayDeNghi');
  const [canCuPhapLy, setCanCuPhapLy] = useState('Thông tư 68/2025/TT-BTC');
  const [phienBan, setPhienBan] = useState('v1.0');
  const [ngayApDung, setNgayApDung] = useState(new Date().toISOString().slice(0, 10));
  const [apDungLoaiHinh, setApDungLoaiHinh] = useState<LoaiHinhDoanhNghiep[]>([]);

  const fileInputRef = useRef<HTMLInputElement>(null);

  const filteredTemplates = useMemo(() => {
    if (filterStatus === 'ALL') return templates;
    return templates.filter((t) => t.trang_thai === filterStatus);
  }, [templates, filterStatus]);

  const handleFilePick = async (file: File) => {
    setUploadError(null);
    setUploadSuccess(null);
    if (!file.name.toLowerCase().endsWith('.docx')) {
      setUploadError('Chỉ hỗ trợ định dạng Microsoft Word .docx (không hỗ trợ .doc cũ).');
      return;
    }
    try {
      const buffer = await file.arrayBuffer();
      const inspected = inspectDocxTemplate(buffer);
      setPendingFile({
        name: file.name,
        buffer,
        fields: inspected.truong_phat_hien,
        loops: inspected.vong_lap_phat_hien,
        customFields: inspected.truong_tuy_bien,
      });
      const baseName = file.name.replace(/\.docx$/i, '');
      setTenBieuMau(baseName);
      setHauToFile(sanitizeFilePrefix(baseName));
    } catch (err) {
      setUploadError(
        `Không thể đọc cấu trúc file Word: ${err instanceof Error ? err.message : 'File bị lỗi hoặc có mật khẩu'}`
      );
    }
  };

  const handleToggleLoaiHinh = (lh: LoaiHinhDoanhNghiep) => {
    setApDungLoaiHinh((prev) =>
      prev.includes(lh) ? prev.filter((item) => item !== lh) : [...prev, lh]
    );
  };

  const handleSaveNewTemplate = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!pendingFile) return;
    if (!tenBieuMau.trim()) {
      setUploadError('Vui lòng nhập tên hiển thị của biểu mẫu.');
      return;
    }
    const newTpl: BieuMauWord = {
      id: `tpl_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
      ten_bieu_mau: tenBieuMau.trim(),
      nhom,
      hau_to_file: sanitizeFilePrefix(hauToFile || tenBieuMau),
      ap_dung_loai_hinh: apDungLoaiHinh,
      can_cu_phap_ly: canCuPhapLy.trim() || 'Mẫu nội bộ',
      phien_ban: phienBan.trim() || 'v1.0',
      ngay_ap_dung: ngayApDung,
      trang_thai: 'HIEU_LUC',
      la_mau_mac_dinh: false,
      ten_file_goc: pendingFile.name,
      kich_thuoc_bytes: pendingFile.buffer.byteLength,
      ngay_tai_len: new Date().toISOString(),
      truong_phat_hien: pendingFile.fields,
      vong_lap_phat_hien: pendingFile.loops,
      file_data: pendingFile.buffer,
    };

    await onSaveTemplate(newTpl);
    setPendingFile(null);
    setTenBieuMau('');
    setApDungLoaiHinh([]);
    setUploadSuccess(
      `Đã lưu mẫu "${newTpl.ten_bieu_mau}" (${newTpl.truong_phat_hien.length} trường, ${newTpl.vong_lap_phat_hien.length} vòng lặp/điều kiện).`
    );
  };

  const handleDownloadOriginal = (tpl: BieuMauWord) => {
    const blob = new Blob([tpl.file_data], {
      type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    });
    triggerBlobDownload(blob, tpl.ten_file_goc || `${tpl.hau_to_file}.docx`);
  };

  const handleToggleExpire = async (tpl: BieuMauWord) => {
    await onSaveTemplate({
      ...tpl,
      trang_thai: tpl.trang_thai === 'HIEU_LUC' ? 'HET_HIEU_LUC' : 'HIEU_LUC',
    });
  };

  return (
    <div className="space-y-6">
      <div className="flex flex-wrap items-start justify-between gap-4">
        <div>
          <h2 className="text-xl font-semibold text-slate-900">
            Kho biểu mẫu Word (.docx) & Quản lý phiên bản
          </h2>
          <p className="mt-1 text-sm text-slate-500">
            Tải lên file Word mẫu của bạn — giữ nguyên 100% định dạng gốc (Quốc hiệu, bảng, chú thích, phần ký tên) và tự động khắc phục lỗi Word tách {`{{truong}}`} thành nhiều run.
          </p>
        </div>
        <div className="flex items-center gap-2 shrink-0">
          <button
            type="button"
            onClick={onRestoreDefaults}
            className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3.5 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap cursor-pointer"
          >
            <RotateCcw className="h-3.5 w-3.5" />
            Khôi phục bộ mẫu chuẩn
          </button>
          <button
            type="button"
            onClick={() => fileInputRef.current?.click()}
            className="inline-flex items-center gap-1.5 rounded-md bg-[#1E3A5F] px-4 py-2 text-xs font-medium text-white hover:bg-[#162C49] whitespace-nowrap cursor-pointer"
          >
            <FileUp className="h-3.5 w-3.5" />
            Tải lên mẫu Word (.docx)
          </button>
          <input
            ref={fileInputRef}
            type="file"
            accept=".docx"
            className="hidden"
            onChange={(e) => {
              const f = e.target.files?.[0];
              if (f) handleFilePick(f);
              e.target.value = '';
            }}
          />
        </div>
      </div>

      {uploadError && (
        <div className="rounded-md border border-red-200 bg-red-50 px-4 py-3 text-sm text-red-800">
          {uploadError}
        </div>
      )}

      {uploadSuccess && (
        <div className="rounded-md border border-emerald-200 bg-emerald-50 px-4 py-3 text-sm text-emerald-900 flex items-center justify-between">
          <span className="flex items-center gap-2">
            <CheckCircle2 className="h-4 w-4 text-emerald-700 shrink-0" />
            {uploadSuccess}
          </span>
          <button
            type="button"
            onClick={() => setUploadSuccess(null)}
            className="text-xs text-emerald-800 underline cursor-pointer"
          >
            Đóng
          </button>
        </div>
      )}

      {/* Khung cấu hình phiên bản sau khi người dùng chọn file .docx */}
      {pendingFile && (
        <form
          onSubmit={handleSaveNewTemplate}
          className="rounded-lg border border-slate-300 bg-white p-6 space-y-5"
        >
          <div className="flex flex-wrap items-start justify-between gap-4 border-b border-slate-200 pb-4">
            <div>
              <h3 className="text-base font-semibold text-slate-900">
                Xác nhận thông tin biểu mẫu vừa tải lên: {pendingFile.name}
              </h3>
              <p className="mt-1 text-xs text-slate-500">
                Hệ thống đã tự động quét XML và nhận diện{' '}
                <strong className="font-mono text-slate-800">{pendingFile.fields.length}</strong> trường đơn,{' '}
                <strong className="font-mono text-slate-800">{pendingFile.loops.length}</strong> vòng lặp/điều kiện
                {pendingFile.customFields.length > 0 &&
                  ` (gồm ${pendingFile.customFields.length} trường tùy biến mới sẽ tự động hiện trên form nhập liệu)`}.
              </p>
            </div>
            <button
              type="button"
              onClick={() => setPendingFile(null)}
              className="text-xs text-slate-500 hover:text-slate-900 cursor-pointer"
            >
              Hủy bỏ
            </button>
          </div>

          <div className="grid grid-cols-1 gap-4 md:grid-cols-3">
            <div className="md:col-span-2">
              <label className="block text-xs font-medium text-slate-700 mb-1.5">
                Tên biểu mẫu *
              </label>
              <input
                type="text"
                className={inputCls}
                value={tenBieuMau}
                onChange={(e) => setTenBieuMau(e.target.value)}
                required
              />
            </div>

            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1.5">
                Nhóm biểu mẫu
              </label>
              <select
                className={inputCls}
                value={nhom}
                onChange={(e) => setNhom(e.target.value as NhomBieuMau)}
              >
                {(Object.keys(TEN_NHOM_BIEU_MAU) as NhomBieuMau[]).map((k) => (
                  <option key={k} value={k}>
                    {TEN_NHOM_BIEU_MAU[k]}
                  </option>
                ))}
              </select>
            </div>

            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1.5">
                Hậu tố tên file xuất (không dấu)
              </label>
              <input
                type="text"
                className={`${inputCls} font-mono`}
                placeholder="VD: GiayDeNghi, DieuLe, BienBanHop"
                value={hauToFile}
                onChange={(e) => setHauToFile(e.target.value)}
              />
              <p className="mt-1 text-xs text-slate-500 font-mono">
                Xuất thành: {`{{ten_viet_tat}}`}_{sanitizeFilePrefix(hauToFile || 'Mau')}.docx
              </p>
            </div>

            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1.5">
                Căn cứ pháp lý / Thông tư ban hành
              </label>
              <input
                type="text"
                className={inputCls}
                placeholder="VD: Thông tư 68/2025/TT-BTC"
                value={canCuPhapLy}
                onChange={(e) => setCanCuPhapLy(e.target.value)}
              />
            </div>

            <div className="grid grid-cols-2 gap-3">
              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1.5">
                  Phiên bản
                </label>
                <input
                  type="text"
                  className={`${inputCls} font-mono`}
                  value={phienBan}
                  onChange={(e) => setPhienBan(e.target.value)}
                />
              </div>
              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1.5">
                  Ngày áp dụng
                </label>
                <input
                  type="date"
                  className={`${inputCls} font-mono tabular-nums`}
                  value={ngayApDung}
                  onChange={(e) => setNgayApDung(e.target.value)}
                />
              </div>
            </div>
          </div>

          <div>
            <label className="block text-xs font-medium text-slate-700 mb-2">
              Loại hình doanh nghiệp áp dụng (bỏ trống nếu dùng chung cho mọi loại hình)
            </label>
            <div className="flex flex-wrap gap-3">
              {(Object.keys(TEN_LOAI_HINH) as LoaiHinhDoanhNghiep[]).map((lh) => (
                <label
                  key={lh}
                  className="inline-flex items-center gap-2 text-sm text-slate-700 cursor-pointer"
                >
                  <input
                    type="checkbox"
                    className="h-4 w-4 accent-[#1E3A5F]"
                    checked={apDungLoaiHinh.includes(lh)}
                    onChange={() => handleToggleLoaiHinh(lh)}
                  />
                  <span>{TEN_LOAI_HINH[lh]}</span>
                </label>
              ))}
            </div>
          </div>

          {/* Danh sách trường phát hiện */}
          <div className="rounded-md bg-slate-50 border border-slate-200 p-3.5 space-y-2 text-xs">
            <div className="font-semibold text-slate-800">
              Trường nhận diện được trong file Word ({pendingFile.fields.length}):
            </div>
            <div className="font-mono text-slate-600 leading-relaxed">
              {pendingFile.fields.length > 0
                ? pendingFile.fields.map((f) => `{{${f}}}`).join('  ·  ')
                : 'Chưa phát hiện thẻ {{...}} nào trong file này.'}
            </div>
            {pendingFile.loops.length > 0 && (
              <div className="pt-1 font-mono text-slate-600">
                <strong className="font-sans text-slate-800">Vòng lặp / Điều kiện: </strong>
                {pendingFile.loops.map((l) => `{#${l}}`).join('  ·  ')}
              </div>
            )}
          </div>

          <div className="flex justify-end gap-3">
            <button
              type="button"
              onClick={() => setPendingFile(null)}
              className="rounded-md border border-slate-300 bg-white px-4 py-2 text-sm font-medium text-slate-700 hover:bg-slate-50 cursor-pointer"
            >
              Hủy
            </button>
            <button
              type="submit"
              className="rounded-md bg-[#1E3A5F] px-5 py-2 text-sm font-medium text-white hover:bg-[#162C49] cursor-pointer"
            >
              Lưu vào kho biểu mẫu
            </button>
          </div>
        </form>
      )}

      {/* Bộ lọc hiệu lực dạng segmented control */}
      <div className="flex items-center justify-between gap-4">
        <div className="inline-flex items-center gap-1 rounded-lg bg-slate-100 p-1">
          {[
            { key: 'HIEU_LUC', label: 'Đang có hiệu lực' },
            { key: 'HET_HIEU_LUC', label: 'Đã hết hiệu lực' },
            { key: 'ALL', label: 'Tất cả biểu mẫu' },
          ].map((tab) => (
            <button
              key={tab.key}
              type="button"
              onClick={() => setFilterStatus(tab.key as 'ALL' | 'HIEU_LUC' | 'HET_HIEU_LUC')}
              className={`rounded-md px-3 py-1.5 text-xs font-medium whitespace-nowrap transition-colors cursor-pointer ${
                filterStatus === tab.key
                  ? 'bg-white text-slate-900 shadow-sm'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              {tab.label}
            </button>
          ))}
        </div>
        <span className="text-xs text-slate-500 font-mono tabular-nums">
          {filteredTemplates.length} biểu mẫu
        </span>
      </div>

      {/* Bảng quản lý phiên bản biểu mẫu */}
      <div className="overflow-x-auto rounded-lg border border-slate-200 bg-white">
        <table className="w-full text-left text-sm">
          <thead className="border-b border-slate-200 bg-slate-50 text-xs font-semibold text-slate-600">
            <tr>
              <th className="px-4 py-3">Biểu mẫu & Căn cứ pháp lý</th>
              <th className="px-4 py-3">Phiên bản / Áp dụng</th>
              <th className="px-4 py-3">Loại hình</th>
              <th className="px-4 py-3 text-center">Trường nhận diện</th>
              <th className="px-4 py-3">Trạng thái</th>
              <th className="px-4 py-3 text-right">Thao tác</th>
            </tr>
          </thead>
          <tbody className="divide-y divide-slate-200">
            {filteredTemplates.length === 0 ? (
              <tr>
                <td colSpan={6} className="px-4 py-10 text-center text-slate-500">
                  Không có biểu mẫu nào trong mục này.
                </td>
              </tr>
            ) : (
              filteredTemplates.map((tpl) => (
                <tr key={tpl.id} className="hover:bg-slate-50/50 align-top">
                  <td className="px-4 py-3">
                    <div className="font-semibold text-slate-900">{tpl.ten_bieu_mau}</div>
                    <div className="mt-0.5 text-xs text-slate-500">
                      {TEN_NHOM_BIEU_MAU[tpl.nhom]} · {tpl.can_cu_phap_ly}
                    </div>
                    <div className="mt-1 font-mono text-xs text-slate-400">
                      File xuất: {`{{ten_viet_tat}}`}_{tpl.hau_to_file}.docx
                    </div>
                  </td>
                  <td className="px-4 py-3 font-mono text-xs tabular-nums text-slate-700">
                    <div>{tpl.phien_ban}</div>
                    <div className="text-slate-500 mt-0.5">
                      {formatVietnameseDateShort(tpl.ngay_ap_dung)}
                    </div>
                  </td>
                  <td className="px-4 py-3 text-xs text-slate-600">
                    {tpl.ap_dung_loai_hinh.length === 0
                      ? 'Mọi loại hình'
                      : tpl.ap_dung_loai_hinh.map((lh) => TEN_LOAI_HINH[lh]).join(', ')}
                  </td>
                  <td className="px-4 py-3 text-center font-mono text-xs tabular-nums text-slate-700">
                    {tpl.truong_phat_hien.length} trường · {tpl.vong_lap_phat_hien.length} khối
                  </td>
                  <td className="px-4 py-3 text-xs font-medium whitespace-nowrap">
                    {tpl.trang_thai === 'HIEU_LUC' ? (
                      <span className="text-emerald-700">Đang hiệu lực</span>
                    ) : (
                      <span className="text-slate-400">Hết hiệu lực</span>
                    )}
                  </td>
                  <td className="px-4 py-3">
                    <div className="flex items-center justify-end gap-2">
                      <button
                        type="button"
                        onClick={() => handleDownloadOriginal(tpl)}
                        className="inline-flex items-center gap-1 rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap cursor-pointer"
                        title="Tải file Word mẫu gốc để xem hoặc chỉnh sửa trong MS Word"
                      >
                        <Download className="h-3.5 w-3.5" />
                        Tải mẫu gốc
                      </button>
                      <button
                        type="button"
                        onClick={() => handleToggleExpire(tpl)}
                        className="inline-flex items-center gap-1 rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap cursor-pointer"
                      >
                        <Archive className="h-3.5 w-3.5" />
                        {tpl.trang_thai === 'HIEU_LUC' ? 'Đánh dấu hết hạn' : 'Kích hoạt lại'}
                      </button>
                      <button
                        type="button"
                        onClick={() => onDeleteTemplate(tpl.id)}
                        className="p-1.5 text-slate-400 hover:text-red-700 cursor-pointer"
                        title="Xóa biểu mẫu"
                      >
                        <Trash2 className="h-4 w-4" />
                      </button>
                    </div>
                  </td>
                </tr>
              ))
            )}
          </tbody>
        </table>
      </div>
    </div>
  );
};

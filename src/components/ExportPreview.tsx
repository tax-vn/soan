import React, { useEffect, useMemo, useState } from 'react';
import {
  AlertCircle,
  AlertTriangle,
  CheckCircle2,
  Download,
  FileArchive,
  FileText,
  Printer,
} from 'lucide-react';
import type {
  BieuMauWord,
  HoSoKhachHang,
  KetQuaKiemTra,
  TheLoaiHoSo,
} from '../types/dossier';
import {
  buildOutputFileName,
  exportDossierZip,
  exportSingleDocx,
  extractDocxPreviewBlocks,
  isDocxLandscape,
  renderDocxBuffer,
  type PreviewBlock,
} from '../utils/docxEngine';
import {
  DANH_SACH_THE_LOAI,
  getTheLoaiCuaBieuMau,
  getTheLoaiCuaLoaiHoSo,
  TEN_LOAI_HINH,
  TEN_LOAI_HO_SO,
  TEN_THE_LOAI_HO_SO,
} from '../utils/vietnamese';
import type { DossierTabKey } from './DossierForm';

interface ExportPreviewProps {
  dossier: HoSoKhachHang;
  templates: BieuMauWord[];
  validationResults: KetQuaKiemTra[];
  onJumpToTab: (tab: DossierTabKey) => void;
  onGoToTemplates?: () => void;
}

const SHORT_CATEGORY_LABEL: Record<TheLoaiHoSo, string> = {
  SO_TAI_CHINH: 'Sở Tài chính',
  BAO_HIEM_XA_HOI: 'BHXH',
  CO_QUAN_THUE: 'Cơ quan Thuế',
};

export const ExportPreview: React.FC<ExportPreviewProps> = ({
  dossier,
  templates,
  validationResults,
  onJumpToTab,
  onGoToTemplates,
}) => {
  const dossierCategory = getTheLoaiCuaLoaiHoSo(dossier.doanh_nghiep.loai_ho_so);
  const [selectedCategory, setSelectedCategory] = useState<'ALL' | TheLoaiHoSo>('ALL');
  const [filterByProcedure, setFilterByProcedure] = useState(true);

  // Các biểu mẫu đang có hiệu lực và phù hợp loại hình doanh nghiệp
  const allLegalTypeTemplates = useMemo(() => {
    return templates.filter(
      (tpl) =>
        tpl.trang_thai === 'HIEU_LUC' &&
        (tpl.ap_dung_loai_hinh.length === 0 ||
          tpl.ap_dung_loai_hinh.includes(dossier.doanh_nghiep.loai_hinh))
    );
  }, [templates, dossier.doanh_nghiep.loai_hinh]);

  // Lọc theo thể loại cơ quan (Sở Tài chính / BHXH / Cơ quan Thuế)
  const categoryTemplates = useMemo(() => {
    if (selectedCategory === 'ALL') return allLegalTypeTemplates;
    return allLegalTypeTemplates.filter(
      (tpl) => getTheLoaiCuaBieuMau(tpl) === selectedCategory
    );
  }, [allLegalTypeTemplates, selectedCategory]);

  // Lọc tiếp theo thủ tục của hồ sơ đang soạn (khớp thể loại & thủ tục hoặc mẫu dùng chung thể loại)
  const procedureTemplates = useMemo(() => {
    const activeProc = dossier.doanh_nghiep.loai_ho_so;
    return categoryTemplates.filter((tpl) => {
      const cat = getTheLoaiCuaBieuMau(tpl);
      if (selectedCategory === 'ALL' && cat !== dossierCategory) {
        return false;
      }
      const nv = tpl.ap_dung_nghiep_vu || [];
      return nv.length === 0 || nv.includes(activeProc);
    });
  }, [categoryTemplates, dossier.doanh_nghiep.loai_ho_so, dossierCategory, selectedCategory]);

  const eligibleTemplates = filterByProcedure ? procedureTemplates : categoryTemplates;

  const [selectedIds, setSelectedIds] = useState<string[]>([]);
  const [previewId, setPreviewId] = useState<string>('');
  const [exportStatus, setExportStatus] = useState<string | null>(null);
  const [exportError, setExportError] = useState<string | null>(null);
  const [isZipping, setIsZipping] = useState(false);

  useEffect(() => {
    const ids = eligibleTemplates.map((t) => t.id);
    setSelectedIds(ids);
    setPreviewId((curr) => (ids.includes(curr) ? curr : ids[0] || ''));
  }, [eligibleTemplates]);

  const previewTemplate = useMemo(
    () => eligibleTemplates.find((t) => t.id === previewId) || eligibleTemplates[0],
    [eligibleTemplates, previewId]
  );

  // Render bản xem trước trực tiếp từ file Word sau khi điền dữ liệu
  const previewResult = useMemo<{
    blocks: PreviewBlock[];
    isLandscape: boolean;
    error: string | null;
  }>(() => {
    if (!previewTemplate) return { blocks: [], isLandscape: false, error: null };
    try {
      const rendered = renderDocxBuffer(previewTemplate.file_data, dossier);
      const blocks = extractDocxPreviewBlocks(rendered);
      const isLandscape = isDocxLandscape(rendered);
      return { blocks, isLandscape, error: null };
    } catch (err) {
      return {
        blocks: [],
        isLandscape: false,
        error:
          err instanceof Error
            ? `Lỗi cú pháp thẻ trong file Word "${previewTemplate.ten_bieu_mau}": ${err.message}`
            : 'Không thể dựng bản xem trước cho biểu mẫu này.',
      };
    }
  }, [previewTemplate, dossier]);

  const errors = validationResults.filter((v) => v.muc_do === 'LOI');
  const warnings = validationResults.filter((v) => v.muc_do === 'CANH_BAO');

  const toggleSelect = (id: string) => {
    setSelectedIds((prev) =>
      prev.includes(id) ? prev.filter((item) => item !== id) : [...prev, id]
    );
  };

  const handleExportSingle = () => {
    if (!previewTemplate) return;
    setExportError(null);
    try {
      const filename = exportSingleDocx(dossier, previewTemplate);
      setExportStatus(`Đã xuất thành công file Word: ${filename}`);
    } catch (err) {
      setExportError(
        err instanceof Error ? err.message : 'Lỗi khi xuất file .docx.'
      );
    }
  };

  const handleExportZip = async () => {
    const chosen = eligibleTemplates.filter((t) => selectedIds.includes(t.id));
    if (chosen.length === 0) {
      setExportError('Vui lòng tick chọn ít nhất 01 biểu mẫu để xuất.');
      return;
    }
    setExportError(null);
    setIsZipping(true);
    try {
      const { zipName, fileCount } = await exportDossierZip(dossier, chosen);
      setExportStatus(`Đã đóng gói đồng bộ ${fileCount} file .docx vào gói: ${zipName}`);
    } catch (err) {
      setExportError(
        err instanceof Error ? err.message : 'Lỗi khi xuất bộ hồ sơ .zip.'
      );
    } finally {
      setIsZipping(false);
    }
  };

  const handlePrintPdf = () => {
    window.print();
  };

  return (
    <div className="space-y-6">
      {/* Đầu trang không in */}
      <div className="no-print flex flex-wrap items-start justify-between gap-4">
        <div>
          <h2 className="text-xl font-semibold text-slate-900">
            Xem trước & Xuất đồng bộ cả bộ hồ sơ
          </h2>
          <p className="mt-1 text-sm text-slate-500">
            {dossier.doanh_nghiep.ten_cong_ty || dossier.ten_hien_thi} ·{' '}
            {TEN_LOAI_HINH[dossier.doanh_nghiep.loai_hinh]} ·{' '}
            {TEN_THE_LOAI_HO_SO[dossierCategory]} ({TEN_LOAI_HO_SO[dossier.doanh_nghiep.loai_ho_so]})
          </p>
        </div>
        <div className="flex flex-wrap items-center gap-2 shrink-0">
          <button
            type="button"
            disabled={!previewTemplate || Boolean(previewResult.error)}
            onClick={handlePrintPdf}
            className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3.5 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-40 whitespace-nowrap cursor-pointer"
          >
            <Printer className="h-3.5 w-3.5" />
            In / Lưu PDF
          </button>
          <button
            type="button"
            disabled={!previewTemplate || Boolean(previewResult.error)}
            onClick={handleExportSingle}
            className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3.5 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-40 whitespace-nowrap cursor-pointer"
          >
            <Download className="h-3.5 w-3.5" />
            Tải file đang xem (.docx)
          </button>
          <button
            type="button"
            disabled={isZipping || selectedIds.length === 0}
            onClick={handleExportZip}
            className="inline-flex items-center gap-1.5 rounded-md bg-[#1E3A5F] px-4 py-2 text-xs font-medium text-white hover:bg-[#162C49] disabled:opacity-40 whitespace-nowrap cursor-pointer"
          >
            <FileArchive className="h-3.5 w-3.5" />
            {isZipping ? 'Đang đóng gói...' : `Tải cả bộ (${selectedIds.length} file .zip)`}
          </button>
        </div>
      </div>

      {/* Kết quả kiểm tra hợp lệ nghiệp vụ trước khi xuất */}
      <div className="no-print rounded-lg border border-slate-200 bg-white p-4">
        {errors.length === 0 && warnings.length === 0 ? (
          <div className="flex items-center gap-2 text-sm font-medium text-emerald-800">
            <CheckCircle2 className="h-4 w-4 text-emerald-700 shrink-0" />
            <span>
              Hồ sơ đã đạt toàn bộ kiểm tra hợp lệ nghiệp vụ (tỷ lệ vốn 100%, CCCD 12 số, số thành viên phù hợp loại hình, có duy nhất 01 ngành chính).
            </span>
          </div>
        ) : (
          <div className="space-y-2">
            <div className="text-sm font-semibold text-slate-900">
              Kiểm tra hợp lệ nghiệp vụ: {errors.length} lỗi cần sửa · {warnings.length} cảnh báo
            </div>
            <div className="divide-y divide-slate-100">
              {validationResults.map((v, idx) => (
                <div key={idx} className="flex items-center justify-between gap-4 py-1.5 text-sm">
                  <div className="flex items-start gap-2">
                    {v.muc_do === 'LOI' ? (
                      <AlertCircle className="h-4 w-4 text-red-700 shrink-0 mt-0.5" />
                    ) : (
                      <AlertTriangle className="h-4 w-4 text-amber-700 shrink-0 mt-0.5" />
                    )}
                    <span className={v.muc_do === 'LOI' ? 'text-red-900' : 'text-amber-900'}>
                      {v.noi_dung}
                    </span>
                  </div>
                  <button
                    type="button"
                    onClick={() => onJumpToTab(v.nhom_tab as DossierTabKey)}
                    className="text-xs font-medium text-[#1E3A5F] hover:underline whitespace-nowrap shrink-0 cursor-pointer"
                  >
                    Sửa ngay
                  </button>
                </div>
              ))}
            </div>
          </div>
        )}
      </div>

      {exportError && (
        <div className="no-print rounded-md border border-red-200 bg-red-50 px-4 py-3 text-sm text-red-800">
          {exportError}
        </div>
      )}

      {exportStatus && (
        <div className="no-print rounded-md border border-emerald-200 bg-emerald-50 px-4 py-3 text-sm text-emerald-900 flex items-center justify-between">
          <span>{exportStatus}</span>
          <button
            type="button"
            onClick={() => setExportStatus(null)}
            className="text-xs text-emerald-800 underline cursor-pointer"
          >
            Đóng
          </button>
        </div>
      )}

      {/* Bố cục 2 cột: Danh sách biểu mẫu trong bộ hồ sơ (trái) + Trang A4 xem trước (phải) */}
      <div className="grid grid-cols-1 gap-6 lg:grid-cols-12 items-start">
        <div className="no-print lg:col-span-4 rounded-lg border border-slate-200 bg-white divide-y divide-slate-200">
          <div className="px-4 py-3 space-y-2.5">
            <div className="flex items-center justify-between gap-2">
              <h3 className="text-sm font-semibold text-slate-900">
                Biểu mẫu trong bộ hồ sơ ({eligibleTemplates.length})
              </h3>
              <button
                type="button"
                onClick={() =>
                  setSelectedIds(
                    selectedIds.length === eligibleTemplates.length
                      ? []
                      : eligibleTemplates.map((t) => t.id)
                  )
                }
                className="text-xs font-medium text-[#1E3A5F] hover:underline whitespace-nowrap shrink-0 cursor-pointer"
              >
                {selectedIds.length === eligibleTemplates.length ? 'Bỏ chọn tất cả' : 'Chọn tất cả'}
              </button>
            </div>

            {/* Lọc theo 3 thể loại cơ quan */}
            <div className="flex flex-wrap gap-1.5">
              <button
                type="button"
                onClick={() => setSelectedCategory('ALL')}
                className={`rounded border px-2 py-1 text-[11px] font-medium cursor-pointer ${
                  selectedCategory === 'ALL'
                    ? 'border-[#1E3A5F] bg-[#1E3A5F] text-white'
                    : 'border-slate-200 bg-slate-50 text-slate-700 hover:bg-slate-100'
                }`}
              >
                Tất cả
              </button>
              {DANH_SACH_THE_LOAI.map((cat) => (
                <button
                  key={cat}
                  type="button"
                  onClick={() => {
                    setSelectedCategory(cat);
                    if (cat !== dossierCategory) {
                      setFilterByProcedure(false);
                    }
                  }}
                  className={`rounded border px-2 py-1 text-[11px] font-medium cursor-pointer ${
                    selectedCategory === cat
                      ? 'border-[#1E3A5F] bg-[#1E3A5F] text-white'
                      : 'border-slate-200 bg-slate-50 text-slate-700 hover:bg-slate-100'
                  }`}
                >
                  {SHORT_CATEGORY_LABEL[cat]}
                </button>
              ))}
            </div>

            <div className="flex items-center gap-2 text-xs">
              <button
                type="button"
                onClick={() => setFilterByProcedure(true)}
                className={`whitespace-nowrap cursor-pointer ${
                  filterByProcedure
                    ? 'font-semibold text-[#1E3A5F]'
                    : 'text-slate-500 hover:text-slate-900'
                }`}
              >
                Theo thủ tục đang chọn ({procedureTemplates.length})
              </button>
              <span className="text-slate-300" aria-hidden="true">·</span>
              <button
                type="button"
                onClick={() => setFilterByProcedure(false)}
                className={`whitespace-nowrap cursor-pointer ${
                  !filterByProcedure
                    ? 'font-semibold text-[#1E3A5F]'
                    : 'text-slate-500 hover:text-slate-900'
                }`}
              >
                Tất cả mẫu ({categoryTemplates.length})
              </button>
            </div>
          </div>

          {eligibleTemplates.length === 0 ? (
            <div className="p-6 text-center text-sm text-slate-500 space-y-3">
              {templates.length === 0 ? (
                <>
                  <p>
                    Hiện chưa có biểu mẫu Cloud nào khả dụng trong tài khoản này. Hãy nạp bộ mẫu chuẩn trong Kho mẫu Word hoặc kiểm tra phân quyền Cloud.
                  </p>
                  {onGoToTemplates && (
                    <button
                      type="button"
                      onClick={onGoToTemplates}
                      className="inline-flex items-center rounded-md bg-[#1E3A5F] px-3.5 py-1.5 text-xs font-medium text-white hover:bg-[#162C49] cursor-pointer"
                    >
                      Mở Kho mẫu Word Cloud
                    </button>
                  )}
                </>
              ) : (
                <p>
                  Chưa có biểu mẫu nào được phân loại cho thủ tục{' '}
                  <strong className="text-slate-700">
                    {TEN_LOAI_HO_SO[dossier.doanh_nghiep.loai_ho_so]}
                  </strong>
                  . Bạn có thể chuyển sang "Tất cả mẫu" ở trên hoặc chọn thể loại khác.
                </p>
              )}
            </div>
          ) : (
            eligibleTemplates.map((tpl) => {
              const isViewing = previewTemplate?.id === tpl.id;
              const isChecked = selectedIds.includes(tpl.id);
              const outName = buildOutputFileName(dossier, tpl);
              const cat = getTheLoaiCuaBieuMau(tpl);
              const nvList = tpl.ap_dung_nghiep_vu || [];
              const nvLabel =
                nvList.length === 0
                  ? 'Dùng chung thể loại'
                  : nvList.map((nv) => TEN_LOAI_HO_SO[nv] || nv).join(', ');
              return (
                <div
                  key={tpl.id}
                  className={`flex items-start gap-3 px-4 py-3 transition-colors ${
                    isViewing ? 'bg-slate-50' : 'hover:bg-slate-50/50'
                  }`}
                >
                  <input
                    type="checkbox"
                    checked={isChecked}
                    onChange={() => toggleSelect(tpl.id)}
                    className="mt-1 h-4 w-4 accent-[#1E3A5F] cursor-pointer"
                    aria-label={`Chọn xuất ${tpl.ten_bieu_mau}`}
                  />
                  <button
                    type="button"
                    onClick={() => setPreviewId(tpl.id)}
                    className="min-w-0 flex-1 text-left cursor-pointer"
                  >
                    <div
                      className={`text-sm font-medium ${
                        isViewing ? 'text-[#1E3A5F]' : 'text-slate-900'
                      }`}
                    >
                      {tpl.ten_bieu_mau}
                    </div>
                    <div className="mt-0.5 truncate font-mono text-xs text-slate-500">
                      {outName}
                    </div>
                    <div className="mt-0.5 text-xs text-slate-400">
                      {SHORT_CATEGORY_LABEL[cat]} · {nvLabel} · {tpl.phien_ban}
                    </div>
                  </button>
                </div>
              );
            })
          )}
        </div>

        {/* Khung xem trước trang A4 */}
        <div className="print-only-container lg:col-span-8">
          {!previewTemplate ? (
            <div className="rounded-lg border border-slate-200 bg-white p-12 text-center text-sm text-slate-500">
              Chọn một biểu mẫu ở cột bên trái để xem trước nội dung đã điền dữ liệu.
            </div>
          ) : previewResult.error ? (
            <div className="rounded-lg border border-red-200 bg-red-50 p-6 text-sm text-red-900 space-y-2">
              <div className="font-semibold">Không thể xem trước biểu mẫu này</div>
              <p>{previewResult.error}</p>
              <p className="text-xs text-red-700">
                Kiểm tra lại các thẻ đóng/mở như {`{#nganh_nghe} ... {/nganh_nghe}`} trong file Word gốc.
              </p>
            </div>
          ) : (
            <div className="space-y-3">
              <div className="no-print flex items-center justify-between text-xs text-slate-500 px-1">
                <span className="flex items-center gap-1.5">
                  <FileText className="h-3.5 w-3.5" />
                  Bản xem trước trực tiếp từ file Word sau khi trộn dữ liệu:{' '}
                  <strong className="font-mono text-slate-800">
                    {buildOutputFileName(dossier, previewTemplate)}
                  </strong>
                </span>
                <span>
                  {previewResult.isLandscape ? 'Khổ A4 ngang' : 'Khổ A4'} · Times New Roman
                </span>
              </div>

              <div
                className={`legal-a4-sheet rounded-lg border border-slate-300 shadow-sm ${
                  previewResult.isLandscape ? 'px-5 py-7' : 'px-10 py-10'
                }`}
              >
                {previewResult.blocks.map((block, bIdx) => {
                  if (block.type === 'paragraph') {
                    const alignCls =
                      block.align === 'center'
                        ? 'text-center'
                        : block.align === 'right'
                        ? 'text-right'
                        : block.align === 'justify'
                        ? 'text-justify'
                        : 'text-left';
                    const spacingCls =
                      (block.spaceAfterPt || 0) >= 110
                        ? 'mb-[2in]'
                        : (block.spaceAfterPt || 0) >= 55
                        ? 'mb-[1in]'
                        : 'mb-2';
                    return (
                      <p key={bIdx} className={`${alignCls} ${spacingCls} min-h-[1em] whitespace-pre-line`}>
                        {block.runs.map((run, rIdx) => {
                          const cls = [
                            run.bold ? 'font-bold' : '',
                            run.italic ? 'italic' : '',
                            run.underline ? 'underline underline-offset-4' : '',
                          ]
                            .filter(Boolean)
                            .join(' ');
                          return (
                            <span key={rIdx} className={cls}>
                              {run.text}
                            </span>
                          );
                        })}
                      </p>
                    );
                  }

                  const isWideTable = block.bordered && (block.colCount || 0) >= 10;

                  return (
                    <div key={bIdx} className="overflow-x-auto">
                      <table
                        className={`${block.bordered ? 'bordered' : 'borderless'} ${
                          isWideTable ? 'text-[10.5px] leading-snug' : ''
                        }`}
                      >
                        <tbody>
                          {block.rows.map((row, rIdx) => (
                            <tr key={rIdx}>
                              {row.map((cell, cIdx) => (
                                <td
                                  key={cIdx}
                                  colSpan={cell.colSpan > 1 ? cell.colSpan : undefined}
                                  rowSpan={cell.rowSpan && cell.rowSpan > 1 ? cell.rowSpan : undefined}
                                  className={isWideTable ? '!px-1 !py-1.5 align-middle' : undefined}
                                >
                                  {cell.paragraphs.map((p, pIdx) => {
                                    const alignCls =
                                      p.align === 'center'
                                        ? 'text-center'
                                        : p.align === 'right'
                                        ? 'text-right'
                                        : p.align === 'justify'
                                        ? 'text-justify'
                                        : 'text-left';
                                    const cellSpacingCls =
                                      (p.spaceAfterPt || 0) >= 110
                                        ? 'mb-[2in]'
                                        : (p.spaceAfterPt || 0) >= 55
                                        ? 'mb-[1in]'
                                        : 'mb-1 last:mb-0';
                                    return (
                                      <p
                                        key={pIdx}
                                        className={`${alignCls} ${cellSpacingCls} whitespace-pre-line`}
                                      >
                                        {p.runs.map((run, runIdx) => {
                                          const cls = [
                                            run.bold ? 'font-bold' : '',
                                            run.italic ? 'italic' : '',
                                            run.underline ? 'underline underline-offset-2' : '',
                                          ]
                                            .filter(Boolean)
                                            .join(' ');
                                          return (
                                            <span key={runIdx} className={cls}>
                                              {run.text}
                                            </span>
                                          );
                                        })}
                                      </p>
                                    );
                                  })}
                                </td>
                              ))}
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    </div>
                  );
                })}
              </div>
            </div>
          )}
        </div>
      </div>
    </div>
  );
};

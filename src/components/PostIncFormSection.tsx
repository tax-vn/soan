import React from 'react';
import { CheckCheck, Plus, RefreshCw, Trash2 } from 'lucide-react';
import type {
  HoSoKhachHang,
  LoaiHinhDoanhNghiep,
  ThanhVienItem,
  ThongTinSauThanhLap,
} from '../types/dossier';
import { createDefaultSauThanhLap } from '../utils/localDb';
import {
  addDaysIso,
  formatVietnameseDateShort,
  formatVietnameseNumber,
  TEN_LOAI_HINH,
} from '../utils/vietnamese';

interface PostIncFormSectionProps {
  dossier: HoSoKhachHang;
  onChange: (updated: HoSoKhachHang) => void;
}

const inputCls =
  'w-full rounded-md border border-slate-300 bg-white px-3 py-2 text-sm text-slate-900 placeholder:text-slate-400 focus:border-[#1E3A5F] focus:outline-none focus:ring-2 focus:ring-[#1E3A5F]/15 transition-colors';
const compactInputCls =
  'w-full rounded border border-slate-300 bg-white px-2.5 py-1.5 text-xs text-slate-900 placeholder:text-slate-400 focus:border-[#1E3A5F] focus:outline-none focus:ring-2 focus:ring-[#1E3A5F]/15 transition-colors';
const labelCls = 'block text-xs font-medium text-slate-700 mb-1.5';

export const PostIncFormSection: React.FC<PostIncFormSectionProps> = ({
  dossier,
  onChange,
}) => {
  const isCoPhan = dossier.doanh_nghiep.loai_hinh === 'CO_PHAN';
  const isTnhh2Tv = dossier.doanh_nghiep.loai_hinh === 'TNHH_2TV';
  const isSupportedLegalType = isCoPhan || isTnhh2Tv;

  const stl: ThongTinSauThanhLap =
    dossier.sau_thanh_lap || createDefaultSauThanhLap(dossier.doanh_nghiep.ngay_ky, isCoPhan);

  const memberNameSuggestions = Array.from(
    new Set(
      [
        ...dossier.thanh_vien.map((t) => t.ho_ten.trim()),
        ...dossier.nguoi_dai_dien.map((r) => r.ho_ten.trim()),
        dossier.thue_ke_toan.ho_ten_ke_toan_truong.trim(),
      ].filter(Boolean)
    )
  );

  const updateStl = <K extends keyof ThongTinSauThanhLap>(
    field: K,
    value: ThongTinSauThanhLap[K]
  ) => {
    const next: ThongTinSauThanhLap = { ...stl, [field]: value };
    if (field === 'ngay_cap_gcn_dkdn' && typeof value === 'string' && value) {
      next.han_gop_von_ngay = addDaysIso(value, 90);
    }
    if (field === 'nhiem_ky_nam' && typeof value === 'string') {
      const years = Number(value) || 0;
      const startY = Number(next.nhiem_ky_tu_nam) || new Date().getFullYear();
      if (years > 0) {
        next.nhiem_ky_den_nam = String(startY + years);
      }
    }
    onChange({
      ...dossier,
      sau_thanh_lap: next,
    });
  };

  const handleSwitchLegalType = (loaiHinh: LoaiHinhDoanhNghiep) => {
    const targetIsCp = loaiHinh === 'CO_PHAN';
    const year = (dossier.doanh_nghiep.ngay_ky || '').slice(0, 4) || String(new Date().getFullYear());
    const defaults = createDefaultSauThanhLap(dossier.doanh_nghiep.ngay_ky, targetIsCp);
    onChange({
      ...dossier,
      doanh_nghiep: {
        ...dossier.doanh_nghiep,
        loai_hinh: loaiHinh,
        loai_ho_so: 'SAU_THANH_LAP',
      },
      sau_thanh_lap: {
        ...stl,
        so_bb_hop: targetIsCp ? `01/${year}/BB-ĐHĐCĐ` : `01/${year}/BB-HĐTV`,
        so_nghi_quyet: targetIsCp ? `01/${year}/NQ-ĐHĐCĐ` : `01/${year}/NQ-HĐTV`,
        so_qd_bo_nhiem_gd: targetIsCp ? `01/${year}/QĐ-HĐQT` : `01/${year}/QĐ-HĐTV`,
        so_bb_hdqt: stl.so_bb_hdqt || defaults.so_bb_hdqt,
        so_nq_hdqt: stl.so_nq_hdqt || defaults.so_nq_hdqt,
      },
    });
  };

  const handleSetProcedurePostInc = () => {
    onChange({
      ...dossier,
      doanh_nghiep: {
        ...dossier.doanh_nghiep,
        loai_ho_so: 'SAU_THANH_LAP',
      },
    });
  };

  const handleSyncFromDossier = () => {
    const year = (dossier.doanh_nghiep.ngay_ky || '').slice(0, 4) || String(new Date().getFullYear());
    const firstTv = dossier.thanh_vien[0]?.ho_ten || dossier.nguoi_dai_dien[0]?.ho_ten || '';
    const secondTv =
      dossier.thanh_vien[1]?.ho_ten ||
      dossier.thue_ke_toan.ho_ten_ke_toan_truong ||
      dossier.nguoi_dai_dien[0]?.ho_ten ||
      '';
    const thirdTv = dossier.thanh_vien[2]?.ho_ten || '';
    const hdqtFromMembers = dossier.thanh_vien
      .map((tv) => tv.ho_ten.trim())
      .filter(Boolean)
      .slice(0, Math.max(3, dossier.thanh_vien.length));

    const next: ThongTinSauThanhLap = {
      ...stl,
      so_bb_hop: isCoPhan ? `01/${year}/BB-ĐHĐCĐ` : `01/${year}/BB-HĐTV`,
      so_nghi_quyet: isCoPhan ? `01/${year}/NQ-ĐHĐCĐ` : `01/${year}/NQ-HĐTV`,
      so_bb_hdqt: `01/${year}/BB-HĐQT`,
      so_nq_hdqt: `01/${year}/NQ-HĐQT`,
      so_qd_bo_nhiem_gd: isCoPhan ? `01/${year}/QĐ-HĐQT` : `01/${year}/QĐ-HĐTV`,
      so_qd_bo_nhiem_kt: `02/${year}/QĐ-GĐ`,
      chu_toa_hop: firstTv,
      thu_ky_hop: secondTv,
      chu_tich_hoi_dong: firstTv,
      nguoi_lap_so:
        dossier.thue_ke_toan.ho_ten_ke_toan_truong ||
        dossier.nguoi_dai_dien[0]?.ho_ten ||
        firstTv,
      ban_kiem_phieu: thirdTv || secondTv || firstTv,
      danh_sach_hdqt: hdqtFromMembers.length > 0 ? hdqtFromMembers : stl.danh_sach_hdqt,
      chu_toa_hdqt: firstTv,
      thu_ky_hdqt: secondTv,
      ngay_cap_gcn_dkdn: stl.ngay_cap_gcn_dkdn || dossier.doanh_nghiep.ngay_ky,
      han_gop_von_ngay: addDaysIso(
        stl.ngay_cap_gcn_dkdn || dossier.doanh_nghiep.ngay_ky,
        90
      ),
      ngay_bo_nhiem_gd: stl.ngay_bo_nhiem_gd || dossier.doanh_nghiep.ngay_ky,
      ngay_bo_nhiem_kt: stl.ngay_bo_nhiem_kt || dossier.doanh_nghiep.ngay_ky,
      ngay_cap_nhat_csh: stl.ngay_cap_nhat_csh || dossier.doanh_nghiep.ngay_ky,
    };

    onChange({
      ...dossier,
      sau_thanh_lap: next,
    });
  };

  const handleAutoFillFullContribution = () => {
    const year = (dossier.doanh_nghiep.ngay_ky || '').slice(0, 4) || String(new Date().getFullYear());
    const payDate = dossier.doanh_nghiep.ngay_ky || stl.ngay_cap_gcn_dkdn;
    const mg = dossier.von.menh_gia_co_phan || 10000;
    const nextTv: ThanhVienItem[] = dossier.thanh_vien.map((tv, idx) => {
      const seq = String(idx + 1).padStart(2, '0');
      const shares = tv.so_co_phan || (mg > 0 ? Math.floor((tv.so_von_gop || 0) / mg) : 0);
      return {
        ...tv,
        so_von_thuc_gop: tv.so_von_gop || 0,
        so_co_phan_thuc_tt: shares,
        hinh_thuc_gop: tv.hinh_thuc_gop || 'Chuyển khoản',
        ngay_hoan_thanh_gop: tv.ngay_hoan_thanh_gop || payDate,
        so_gcn_von_gop: isCoPhan ? `${seq}/${year}/CP` : `${seq}/${year}/GCN-PVG`,
      };
    });

    onChange({
      ...dossier,
      thanh_vien: nextTv,
    });
  };

  const updateMemberField = <K extends keyof ThanhVienItem>(
    id: string,
    field: K,
    value: ThanhVienItem[K]
  ) => {
    const mg = dossier.von.menh_gia_co_phan || 10000;
    const nextTv = dossier.thanh_vien.map((tv) => {
      if (tv.id !== id) return tv;
      const updated: ThanhVienItem = { ...tv, [field]: value };
      if (field === 'so_co_phan_thuc_tt' && typeof value === 'number') {
        updated.so_von_thuc_gop = value * mg;
      } else if (field === 'so_von_thuc_gop' && typeof value === 'number' && isCoPhan && mg > 0) {
        updated.so_co_phan_thuc_tt = Math.floor(value / mg);
      }
      return updated;
    });
    onChange({
      ...dossier,
      thanh_vien: nextTv,
    });
  };

  const updateHdqtMember = (idx: number, val: string) => {
    const nextList = [...(stl.danh_sach_hdqt || [])];
    nextList[idx] = val;
    updateStl('danh_sach_hdqt', nextList);
  };

  const addHdqtMember = () => {
    updateStl('danh_sach_hdqt', [...(stl.danh_sach_hdqt || []), '']);
  };

  const removeHdqtMember = (idx: number) => {
    updateStl(
      'danh_sach_hdqt',
      (stl.danh_sach_hdqt || []).filter((_, i) => i !== idx)
    );
  };

  const syncHdqtFromShareholders = () => {
    const names = dossier.thanh_vien.map((tv) => tv.ho_ten.trim()).filter(Boolean);
    if (names.length > 0) {
      updateStl('danh_sach_hdqt', names);
    }
  };

  const hdqtList = stl.danh_sach_hdqt || [];

  return (
    <div className="space-y-6">
      {/* Datalist gợi ý họ tên từ danh sách thành viên / NĐDPL */}
      <datalist id="post-inc-member-names">
        {memberNameSuggestions.map((name) => (
          <option key={name} value={name} />
        ))}
      </datalist>
      <datalist id="post-inc-accounting-regime">
        <option value="Thông tư 99/2025/TT-BTC" />
        <option value="Chế độ kế toán doanh nghiệp nhỏ và vừa" />
      </datalist>

      {/* Tiêu đề & Nút đồng bộ nhanh */}
      <div className="flex flex-wrap items-start justify-between gap-4">
        <div>
          <h2 className="text-lg font-semibold text-slate-900">
            i. Bộ hồ sơ nội bộ sau khi thành lập
          </h2>
          <p className="mt-1 text-sm text-slate-500">
            {isCoPhan
              ? 'Đang soạn bộ 10 biểu mẫu Công ty Cổ phần (BB/NQ ĐHĐCĐ, BB/NQ HĐQT, QĐ bổ nhiệm GĐ & KTT, BB thanh toán CP, Cổ phiếu, Sổ ĐKCĐ, Sổ CSH hưởng lợi).'
              : isTnhh2Tv
              ? 'Đang soạn bộ 08 biểu mẫu Công ty TNHH 2TV trở lên (BB/NQ HĐTV, QĐ bổ nhiệm GĐ & KTT, BB xác nhận góp vốn, GCN phần vốn góp, Sổ ĐKTV, Sổ CSH hưởng lợi).'
              : `Loại hình hiện tại (${TEN_LOAI_HINH[dossier.doanh_nghiep.loai_hinh]}) chưa có bộ mẫu nội bộ riêng — chọn TNHH 2TV hoặc Công ty Cổ phần để sử dụng trọn bộ mẫu.`}
          </p>
        </div>
        <button
          type="button"
          onClick={handleSyncFromDossier}
          className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3.5 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap shrink-0 cursor-pointer"
        >
          <RefreshCw className="h-3.5 w-3.5" />
          Đồng bộ số hiệu & nhân sự từ hồ sơ
        </button>
      </div>

      {/* Gợi ý chuyển nhanh loại hình hoặc loại nghiệp vụ nếu cần */}
      {(!isSupportedLegalType || dossier.doanh_nghiep.loai_ho_so !== 'SAU_THANH_LAP') && (
        <div className="rounded-lg border border-slate-200 bg-slate-50 px-4 py-3 flex flex-wrap items-center justify-between gap-3 text-xs text-slate-700">
          {!isSupportedLegalType ? (
            <span>
              Hai bộ biểu mẫu nội bộ sau thành lập áp dụng cho <strong>Công ty TNHH 2TV trở lên</strong> (8 mẫu) và <strong>Công ty Cổ phần</strong> (10 mẫu).
            </span>
          ) : (
            <span>
              Loại thủ tục hiện tại là <strong>{dossier.doanh_nghiep.loai_ho_so === 'THANH_LAP_MOI' ? 'Đăng ký thành lập mới' : dossier.doanh_nghiep.loai_ho_so}</strong>. Chuyển sang <strong>Hồ sơ nội bộ sau thành lập</strong> để màn hình Xem trước & Xuất tự động hiển thị đúng {isCoPhan ? '10' : '8'} biểu mẫu này.
            </span>
          )}
          <div className="flex flex-wrap items-center gap-2">
            {!isSupportedLegalType ? (
              <>
                <button
                  type="button"
                  onClick={() => handleSwitchLegalType('TNHH_2TV')}
                  className="rounded-md bg-[#1E3A5F] px-3 py-1.5 text-xs font-medium text-white hover:bg-[#162C49] whitespace-nowrap cursor-pointer"
                >
                  Dùng bộ TNHH 2TV (8 mẫu)
                </button>
                <button
                  type="button"
                  onClick={() => handleSwitchLegalType('CO_PHAN')}
                  className="rounded-md border border-[#1E3A5F] bg-white px-3 py-1.5 text-xs font-medium text-[#1E3A5F] hover:bg-slate-50 whitespace-nowrap cursor-pointer"
                >
                  Dùng bộ Cổ phần (10 mẫu)
                </button>
              </>
            ) : (
              <button
                type="button"
                onClick={handleSetProcedurePostInc}
                className="rounded-md bg-[#1E3A5F] px-3 py-1.5 text-xs font-medium text-white hover:bg-[#162C49] whitespace-nowrap cursor-pointer"
              >
                Chọn nghiệp vụ "Hồ sơ nội bộ sau thành lập"
              </button>
            )}
          </div>
        </div>
      )}

      {/* PHẦN 1: THÔNG TIN CHUNG SAU KHI CẤP GCN ĐKDN & KẾ TOÁN */}
      <div className="rounded-lg border border-slate-200 p-4 space-y-4">
        <div>
          <h3 className="text-sm font-semibold text-slate-900">
            1. Thông tin sau cấp GCN ĐKDN, Ngân hàng & Bổ nhiệm kế toán
          </h3>
          <p className="text-xs text-slate-500">
            Toàn bộ văn bản sau thành lập phải ghi ngày lập sau ngày được cấp GCN ĐKDN lần đầu. Hạn góp vốn tự tính 90 ngày theo Luật Doanh nghiệp.
          </p>
        </div>

        <div className="grid grid-cols-1 gap-4 md:grid-cols-3">
          <div>
            <label className={labelCls}>Ngày cấp GCN ĐKDN lần đầu</label>
            <input
              type="date"
              className={inputCls}
              value={stl.ngay_cap_gcn_dkdn}
              onChange={(e) => updateStl('ngay_cap_gcn_dkdn', e.target.value)}
            />
          </div>

          <div>
            <label className={labelCls}>
              Hạn chót {isCoPhan ? 'thanh toán cổ phần' : 'góp đủ vốn'} (90 ngày)
            </label>
            <input
              type="date"
              className={inputCls}
              value={stl.han_gop_von_ngay}
              onChange={(e) => updateStl('han_gop_von_ngay', e.target.value)}
            />
            {stl.han_gop_von_ngay && (
              <p className="mt-1 text-xs text-slate-500">
                Hiển thị trên mẫu: {formatVietnameseDateShort(stl.han_gop_von_ngay)}
              </p>
            )}
          </div>

          <div>
            <label className={labelCls}>Ngân hàng mở tài khoản công ty</label>
            <input
              type="text"
              className={inputCls}
              placeholder="VD: Ngân hàng TMCP Ngoại thương Việt Nam (Vietcombank)"
              value={stl.ngan_hang_mo_tk}
              onChange={(e) => updateStl('ngan_hang_mo_tk', e.target.value)}
            />
          </div>

          <div>
            <label className={labelCls}>Chế độ kế toán áp dụng</label>
            <input
              type="text"
              list="post-inc-accounting-regime"
              className={inputCls}
              placeholder="VD: Thông tư 99/2025/TT-BTC"
              value={stl.che_do_ke_toan}
              onChange={(e) => updateStl('che_do_ke_toan', e.target.value)}
            />
          </div>

          <div>
            <label className={labelCls}>Chức danh bổ nhiệm kế toán</label>
            <select
              className={inputCls}
              value={stl.chuc_danh_ke_toan}
              onChange={(e) =>
                updateStl(
                  'chuc_danh_ke_toan',
                  e.target.value as 'Kế toán trưởng' | 'Người phụ trách kế toán'
                )
              }
            >
              <option value="Người phụ trách kế toán">Người phụ trách kế toán</option>
              <option value="Kế toán trưởng">Kế toán trưởng</option>
            </select>
          </div>

          <div>
            <label className={labelCls}>Trình độ chuyên môn kế toán</label>
            <input
              type="text"
              className={inputCls}
              placeholder="VD: Cử nhân Kế toán"
              value={stl.trinh_do_ke_toan}
              onChange={(e) => updateStl('trinh_do_ke_toan', e.target.value)}
            />
          </div>

          <div>
            <label className={labelCls}>
              Họ tên KTT / Phụ trách kế toán (đồng bộ Tab g)
            </label>
            <input
              type="text"
              className={inputCls}
              placeholder="VD: Phạm Thị Lan"
              value={dossier.thue_ke_toan.ho_ten_ke_toan_truong}
              onChange={(e) =>
                onChange({
                  ...dossier,
                  thue_ke_toan: {
                    ...dossier.thue_ke_toan,
                    ho_ten_ke_toan_truong: e.target.value,
                  },
                })
              }
            />
          </div>

          <div>
            <label className={labelCls}>Số CCCD / Định danh kế toán (đồng bộ Tab g)</label>
            <input
              type="text"
              className={`${inputCls} font-mono tabular-nums`}
              placeholder="12 chữ số CCCD"
              value={dossier.thue_ke_toan.so_dinh_danh_ke_toan}
              onChange={(e) =>
                onChange({
                  ...dossier,
                  thue_ke_toan: {
                    ...dossier.thue_ke_toan,
                    so_dinh_danh_ke_toan: e.target.value,
                  },
                })
              }
            />
          </div>

          <div>
            <label className={labelCls}>Người lập sổ (Sổ ĐKTV / ĐKCĐ / CSHHL)</label>
            <input
              type="text"
              list="post-inc-member-names"
              className={inputCls}
              placeholder="VD: Phạm Thị Lan"
              value={stl.nguoi_lap_so}
              onChange={(e) => updateStl('nguoi_lap_so', e.target.value)}
            />
          </div>

          <div>
            <label className={labelCls}>Ngày hiệu lực bổ nhiệm Giám đốc</label>
            <input
              type="date"
              className={inputCls}
              value={stl.ngay_bo_nhiem_gd}
              onChange={(e) => updateStl('ngay_bo_nhiem_gd', e.target.value)}
            />
          </div>

          <div>
            <label className={labelCls}>Ngày hiệu lực bổ nhiệm KTT / PTKT</label>
            <input
              type="date"
              className={inputCls}
              value={stl.ngay_bo_nhiem_kt}
              onChange={(e) => updateStl('ngay_bo_nhiem_kt', e.target.value)}
            />
          </div>

          <div>
            <label className={labelCls}>Ngày xác định / cập nhật CSH hưởng lợi</label>
            <input
              type="date"
              className={inputCls}
              value={stl.ngay_cap_nhat_csh}
              onChange={(e) => updateStl('ngay_cap_nhat_csh', e.target.value)}
            />
          </div>
        </div>
      </div>

      {/* PHẦN 2: SỐ HIỆU VĂN BẢN & CUỘC HỌP LẦN THỨ NHẤT */}
      <div className="rounded-lg border border-slate-200 p-4 space-y-4">
        <div>
          <h3 className="text-sm font-semibold text-slate-900">
            2. Số hiệu văn bản & Diễn biến cuộc họp{' '}
            {isCoPhan ? 'Đại hội đồng cổ đông lần thứ nhất' : 'Hội đồng thành viên lần thứ nhất'}
          </h3>
          <p className="text-xs text-slate-500">
            Tự động điền vào Biên bản họp, Nghị quyết và các Quyết định bổ nhiệm liên quan.
          </p>
        </div>

        <div className="grid grid-cols-1 gap-4 md:grid-cols-4">
          <div>
            <label className={labelCls}>
              {isCoPhan ? 'Số BB họp ĐHĐCĐ' : 'Số BB họp HĐTV'}
            </label>
            <input
              type="text"
              className={`${inputCls} font-mono`}
              placeholder={isCoPhan ? '01/2026/BB-ĐHĐCĐ' : '01/2026/BB-HĐTV'}
              value={stl.so_bb_hop}
              onChange={(e) => updateStl('so_bb_hop', e.target.value)}
            />
          </div>

          <div>
            <label className={labelCls}>
              {isCoPhan ? 'Số Nghị quyết ĐHĐCĐ' : 'Số Nghị quyết HĐTV'}
            </label>
            <input
              type="text"
              className={`${inputCls} font-mono`}
              placeholder={isCoPhan ? '01/2026/NQ-ĐHĐCĐ' : '01/2026/NQ-HĐTV'}
              value={stl.so_nghi_quyet}
              onChange={(e) => updateStl('so_nghi_quyet', e.target.value)}
            />
          </div>

          <div>
            <label className={labelCls}>Số QĐ bổ nhiệm Giám đốc</label>
            <input
              type="text"
              className={`${inputCls} font-mono`}
              placeholder={isCoPhan ? '01/2026/QĐ-HĐQT' : '01/2026/QĐ-HĐTV'}
              value={stl.so_qd_bo_nhiem_gd}
              onChange={(e) => updateStl('so_qd_bo_nhiem_gd', e.target.value)}
            />
          </div>

          <div>
            <label className={labelCls}>Số QĐ bổ nhiệm KTT / PTKT</label>
            <input
              type="text"
              className={`${inputCls} font-mono`}
              placeholder="02/2026/QĐ-GĐ"
              value={stl.so_qd_bo_nhiem_kt}
              onChange={(e) => updateStl('so_qd_bo_nhiem_kt', e.target.value)}
            />
          </div>
        </div>

        <div className="grid grid-cols-1 gap-4 md:grid-cols-3">
          <div>
            <label className={labelCls}>Chủ tọa cuộc họp</label>
            <input
              type="text"
              list="post-inc-member-names"
              className={inputCls}
              placeholder="Họ và tên Chủ tọa"
              value={stl.chu_toa_hop}
              onChange={(e) => updateStl('chu_toa_hop', e.target.value)}
            />
          </div>

          <div>
            <label className={labelCls}>Thư ký cuộc họp</label>
            <input
              type="text"
              list="post-inc-member-names"
              className={inputCls}
              placeholder="Họ và tên Thư ký"
              value={stl.thu_ky_hop}
              onChange={(e) => updateStl('thu_ky_hop', e.target.value)}
            />
          </div>

          <div>
            <label className={labelCls}>
              {isCoPhan ? 'Chủ tịch Hội đồng quản trị' : 'Chủ tịch Hội đồng thành viên'}
            </label>
            <input
              type="text"
              list="post-inc-member-names"
              className={inputCls}
              placeholder={isCoPhan ? 'Họ tên Chủ tịch HĐQT' : 'Họ tên Chủ tịch HĐTV'}
              value={stl.chu_tich_hoi_dong}
              onChange={(e) => updateStl('chu_tich_hoi_dong', e.target.value)}
            />
          </div>
        </div>

        <div className="grid grid-cols-2 gap-4 md:grid-cols-6">
          <div>
            <label className={labelCls}>Giờ bắt đầu</label>
            <input
              type="text"
              className={`${inputCls} font-mono tabular-nums`}
              value={stl.gio_bat_dau}
              onChange={(e) => updateStl('gio_bat_dau', e.target.value)}
            />
          </div>
          <div>
            <label className={labelCls}>Phút bắt đầu</label>
            <input
              type="text"
              className={`${inputCls} font-mono tabular-nums`}
              value={stl.phut_bat_dau}
              onChange={(e) => updateStl('phut_bat_dau', e.target.value)}
            />
          </div>
          <div>
            <label className={labelCls}>Giờ kết thúc</label>
            <input
              type="text"
              className={`${inputCls} font-mono tabular-nums`}
              value={stl.gio_ket_thuc}
              onChange={(e) => updateStl('gio_ket_thuc', e.target.value)}
            />
          </div>
          <div>
            <label className={labelCls}>Phút kết thúc</label>
            <input
              type="text"
              className={`${inputCls} font-mono tabular-nums`}
              value={stl.phut_ket_thuc}
              onChange={(e) => updateStl('phut_ket_thuc', e.target.value)}
            />
          </div>
          <div>
            <label className={labelCls}>Nhiệm kỳ (năm)</label>
            <input
              type="text"
              className={`${inputCls} font-mono tabular-nums`}
              placeholder="05"
              value={stl.nhiem_ky_nam}
              onChange={(e) => updateStl('nhiem_ky_nam', e.target.value)}
            />
          </div>
          <div>
            <label className={labelCls}>Từ năm – Đến năm</label>
            <div className="flex items-center gap-1.5">
              <input
                type="text"
                className={`${inputCls} font-mono tabular-nums px-2`}
                placeholder="2026"
                value={stl.nhiem_ky_tu_nam}
                onChange={(e) => updateStl('nhiem_ky_tu_nam', e.target.value)}
              />
              <span className="text-slate-400">–</span>
              <input
                type="text"
                className={`${inputCls} font-mono tabular-nums px-2`}
                placeholder="2031"
                value={stl.nhiem_ky_den_nam}
                onChange={(e) => updateStl('nhiem_ky_den_nam', e.target.value)}
              />
            </div>
          </div>
        </div>

        <div className="grid grid-cols-1 gap-4 md:grid-cols-4">
          <div>
            <label className={labelCls}>Tỷ lệ tán thành (%)</label>
            <input
              type="text"
              className={`${inputCls} font-mono tabular-nums`}
              value={stl.ty_le_tan_thanh}
              onChange={(e) => updateStl('ty_le_tan_thanh', e.target.value)}
            />
          </div>
          <div>
            <label className={labelCls}>Không tán thành (%)</label>
            <input
              type="text"
              className={`${inputCls} font-mono tabular-nums`}
              value={stl.ty_le_khong_tan_thanh}
              onChange={(e) => updateStl('ty_le_khong_tan_thanh', e.target.value)}
            />
          </div>
          <div>
            <label className={labelCls}>
              {isCoPhan ? 'Không có ý kiến (%)' : 'Ý kiến khác (%)'}
            </label>
            <input
              type="text"
              className={`${inputCls} font-mono tabular-nums`}
              value={stl.ty_le_y_kien_khac}
              onChange={(e) => updateStl('ty_le_y_kien_khac', e.target.value)}
            />
          </div>
          {!isCoPhan && (
            <div>
              <label className={labelCls}>Nội dung ý kiến khác (nếu có)</label>
              <input
                type="text"
                className={inputCls}
                placeholder="Không có"
                value={stl.y_kien_khac}
                onChange={(e) => updateStl('y_kien_khac', e.target.value)}
              />
            </div>
          )}
          {isCoPhan && (
            <div>
              <label className={labelCls}>Ban kiểm phiếu ĐHĐCĐ</label>
              <input
                type="text"
                list="post-inc-member-names"
                className={inputCls}
                placeholder="Họ tên Trưởng/thành viên Ban kiểm phiếu"
                value={stl.ban_kiem_phieu}
                onChange={(e) => updateStl('ban_kiem_phieu', e.target.value)}
              />
            </div>
          )}
        </div>
      </div>

      {/* PHẦN 3 (RIÊNG CÔNG TY CỔ PHẦN): HĐQT, BAN KIỂM SOÁT & BỔ NHIỆM GIÁM ĐỐC */}
      {isCoPhan && (
        <div className="rounded-lg border border-slate-200 p-4 space-y-4">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <div>
              <h3 className="text-sm font-semibold text-slate-900">
                3. Hội đồng quản trị, Ban kiểm soát & Bổ nhiệm Giám đốc (Công ty Cổ phần)
              </h3>
              <p className="text-xs text-slate-500">
                Dùng cho Biên bản họp & Nghị quyết ĐHĐCĐ, Biên bản họp & Nghị quyết HĐQT, Quyết định bổ nhiệm Giám đốc và Sổ đăng ký cổ đông.
              </p>
            </div>
            <button
              type="button"
              onClick={syncHdqtFromShareholders}
              className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap cursor-pointer"
            >
              Lấy thành viên HĐQT từ danh sách cổ đông
            </button>
          </div>

          {/* Danh sách thành viên HĐQT */}
          <div className="space-y-2">
            <div className="flex items-center justify-between">
              <label className="text-xs font-medium text-slate-700">
                Danh sách thành viên Hội đồng quản trị (03–11 người theo Luật DN)
              </label>
              <button
                type="button"
                onClick={addHdqtMember}
                className="inline-flex items-center gap-1 text-xs font-medium text-[#1E3A5F] hover:underline cursor-pointer"
              >
                <Plus className="h-3.5 w-3.5" />
                Thêm thành viên HĐQT
              </button>
            </div>
            {hdqtList.length === 0 ? (
              <p className="text-xs text-slate-500 italic">
                Chưa nhập riêng danh sách HĐQT — hệ thống sẽ tự lấy 03 cổ đông đầu tiên trong Tab d.
              </p>
            ) : (
              <div className="grid grid-cols-1 gap-2.5 md:grid-cols-3">
                {hdqtList.map((name, idx) => (
                  <div key={idx} className="flex items-center gap-1.5">
                    <span className="font-mono text-xs text-slate-400 w-5 shrink-0">
                      {idx + 1}.
                    </span>
                    <input
                      type="text"
                      list="post-inc-member-names"
                      className={compactInputCls}
                      placeholder={`Thành viên HĐQT ${idx + 1}`}
                      value={name}
                      onChange={(e) => updateHdqtMember(idx, e.target.value)}
                    />
                    <button
                      type="button"
                      onClick={() => removeHdqtMember(idx)}
                      className="rounded p-1 text-slate-400 hover:bg-red-50 hover:text-red-700 cursor-pointer"
                      title="Xóa"
                    >
                      <Trash2 className="h-3.5 w-3.5" />
                    </button>
                  </div>
                ))}
              </div>
            )}
          </div>

          {/* Ban kiểm soát & Thù lao */}
          <div className="grid grid-cols-1 gap-4 md:grid-cols-3 border-t border-slate-100 pt-4">
            <div>
              <label className={labelCls}>Thù lao, lương HĐQT & BKS năm đầu</label>
              <input
                type="text"
                className={inputCls}
                placeholder="VD: Theo quy chế tài chính và kết quả kinh doanh"
                value={stl.thu_lao_hdqt_bks}
                onChange={(e) => updateStl('thu_lao_hdqt_bks', e.target.value)}
              />
            </div>

            <div>
              <label className={labelCls}>Số cổ phần ưu đãi (nếu có)</label>
              <input
                type="number"
                min={0}
                className={`${inputCls} font-mono tabular-nums`}
                value={stl.co_phan_uu_dai || 0}
                onChange={(e) => updateStl('co_phan_uu_dai', Number(e.target.value) || 0)}
              />
            </div>

            <div className="flex items-end pb-2">
              <label className="inline-flex items-center gap-2 text-xs font-medium text-slate-700 cursor-pointer">
                <input
                  type="checkbox"
                  checked={stl.co_ban_kiem_soat}
                  onChange={(e) => updateStl('co_ban_kiem_soat', e.target.checked)}
                  className="h-4 w-4 accent-[#1E3A5F]"
                />
                Công ty có thành lập Ban kiểm soát
              </label>
            </div>

            {stl.co_ban_kiem_soat && (
              <>
                <div>
                  <label className={labelCls}>Nhiệm kỳ Ban kiểm soát (năm)</label>
                  <input
                    type="text"
                    className={`${inputCls} font-mono tabular-nums`}
                    placeholder="05"
                    value={stl.nhiem_ky_bks_nam}
                    onChange={(e) => updateStl('nhiem_ky_bks_nam', e.target.value)}
                  />
                </div>
                <div className="md:col-span-2">
                  <label className={labelCls}>Danh sách thành viên Ban kiểm soát</label>
                  <input
                    type="text"
                    className={inputCls}
                    placeholder="VD: 1. Ông/Bà ...; 2. Ông/Bà ...; 3. Ông/Bà ..."
                    value={stl.danh_sach_bks}
                    onChange={(e) => updateStl('danh_sach_bks', e.target.value)}
                  />
                </div>
              </>
            )}
          </div>

          {/* Cuộc họp HĐQT lần thứ nhất & Giám đốc */}
          <div className="grid grid-cols-1 gap-4 md:grid-cols-4 border-t border-slate-100 pt-4">
            <div>
              <label className={labelCls}>Số BB họp HĐQT lần 1</label>
              <input
                type="text"
                className={`${inputCls} font-mono`}
                placeholder="01/2026/BB-HĐQT"
                value={stl.so_bb_hdqt}
                onChange={(e) => updateStl('so_bb_hdqt', e.target.value)}
              />
            </div>
            <div>
              <label className={labelCls}>Số Nghị quyết HĐQT</label>
              <input
                type="text"
                className={`${inputCls} font-mono`}
                placeholder="01/2026/NQ-HĐQT"
                value={stl.so_nq_hdqt}
                onChange={(e) => updateStl('so_nq_hdqt', e.target.value)}
              />
            </div>
            <div>
              <label className={labelCls}>Chủ tọa cuộc họp HĐQT</label>
              <input
                type="text"
                list="post-inc-member-names"
                className={inputCls}
                value={stl.chu_toa_hdqt}
                onChange={(e) => updateStl('chu_toa_hdqt', e.target.value)}
              />
            </div>
            <div>
              <label className={labelCls}>Thư ký cuộc họp HĐQT</label>
              <input
                type="text"
                list="post-inc-member-names"
                className={inputCls}
                value={stl.thu_ky_hdqt}
                onChange={(e) => updateStl('thu_ky_hdqt', e.target.value)}
              />
            </div>
            <div>
              <label className={labelCls}>Giờ bắt đầu họp HĐQT</label>
              <div className="flex items-center gap-1.5">
                <input
                  type="text"
                  className={`${inputCls} font-mono tabular-nums px-2`}
                  value={stl.gio_bat_dau_hdqt}
                  onChange={(e) => updateStl('gio_bat_dau_hdqt', e.target.value)}
                />
                <span className="text-xs text-slate-400">h</span>
                <input
                  type="text"
                  className={`${inputCls} font-mono tabular-nums px-2`}
                  value={stl.phut_bat_dau_hdqt}
                  onChange={(e) => updateStl('phut_bat_dau_hdqt', e.target.value)}
                />
              </div>
            </div>
            <div>
              <label className={labelCls}>Giờ kết thúc họp HĐQT</label>
              <div className="flex items-center gap-1.5">
                <input
                  type="text"
                  className={`${inputCls} font-mono tabular-nums px-2`}
                  value={stl.gio_ket_thuc_hdqt}
                  onChange={(e) => updateStl('gio_ket_thuc_hdqt', e.target.value)}
                />
                <span className="text-xs text-slate-400">h</span>
                <input
                  type="text"
                  className={`${inputCls} font-mono tabular-nums px-2`}
                  value={stl.phut_ket_thuc_hdqt}
                  onChange={(e) => updateStl('phut_ket_thuc_hdqt', e.target.value)}
                />
              </div>
            </div>
            <div>
              <label className={labelCls}>Thời hạn bổ nhiệm Giám đốc (năm)</label>
              <input
                type="text"
                className={`${inputCls} font-mono tabular-nums`}
                placeholder="05"
                value={stl.thoi_han_bo_nhiem_gd}
                onChange={(e) => updateStl('thoi_han_bo_nhiem_gd', e.target.value)}
              />
            </div>
            <div>
              <label className={labelCls}>Mức lương, thù lao Giám đốc</label>
              <input
                type="text"
                className={inputCls}
                placeholder="Theo quyết định của Hội đồng quản trị"
                value={stl.muc_luong_gd}
                onChange={(e) => updateStl('muc_luong_gd', e.target.value)}
              />
            </div>
          </div>
        </div>
      )}

      {/* PHẦN 4: XÁC NHẬN GÓP VỐN / THANH TOÁN CỔ PHẦN THEO TỪNG THÀNH VIÊN / CỔ ĐÔNG */}
      <div className="rounded-lg border border-slate-200 p-4 space-y-4">
        <div className="flex flex-wrap items-center justify-between gap-3">
          <div>
            <h3 className="text-sm font-semibold text-slate-900">
              {isCoPhan
                ? '4. Chi tiết thanh toán cổ phần & Số Cổ phiếu theo từng cổ đông'
                : '3. Chi tiết xác nhận góp vốn & Số GCN phần vốn góp theo từng thành viên'}
            </h3>
            <p className="text-xs text-slate-500">
              Dữ liệu bảng này tự động sinh riêng từng trang cho mỗi{' '}
              {isCoPhan
                ? 'cổ đông trong Biên bản xác nhận thanh toán cổ phần, Cổ phiếu và Sổ đăng ký cổ đông'
                : 'thành viên trong Biên bản xác nhận góp vốn, Giấy chứng nhận phần vốn góp và Sổ đăng ký thành viên'}
              .
            </p>
          </div>
          {dossier.thanh_vien.length > 0 && (
            <button
              type="button"
              onClick={handleAutoFillFullContribution}
              className="inline-flex items-center gap-1.5 rounded-md bg-[#1E3A5F] px-3.5 py-2 text-xs font-medium text-white hover:bg-[#162C49] whitespace-nowrap shrink-0 cursor-pointer"
            >
              <CheckCheck className="h-3.5 w-3.5" />
              Điền đủ 100% theo cam kết & tự đánh số
            </button>
          )}
        </div>

        {dossier.thanh_vien.length === 0 ? (
          <div className="rounded-md border border-dashed border-slate-300 p-6 text-center text-sm text-slate-500">
            Chưa có danh sách {isCoPhan ? 'cổ đông' : 'thành viên'} ở Tab d. Vui lòng thêm{' '}
            {isCoPhan ? 'cổ đông' : 'thành viên'} tại Tab d trước.
          </div>
        ) : (
          <div className="overflow-x-auto">
            <table className="w-full border-collapse text-left text-xs">
              <thead>
                <tr className="border-b border-slate-200 bg-slate-50 text-slate-600">
                  <th className="px-2.5 py-2 font-medium w-8">STT</th>
                  <th className="px-2.5 py-2 font-medium min-w-[150px]">
                    {isCoPhan ? 'Cổ đông' : 'Thành viên'}
                  </th>
                  <th className="px-2.5 py-2 font-medium min-w-[120px] text-right">
                    {isCoPhan ? 'CP đăng ký' : 'Cam kết (đồng)'}
                  </th>
                  <th className="px-2.5 py-2 font-medium min-w-[130px]">
                    {isCoPhan ? 'CP thực thanh toán' : 'Thực góp (đồng)'}
                  </th>
                  <th className="px-2.5 py-2 font-medium min-w-[115px]">Hình thức</th>
                  <th className="px-2.5 py-2 font-medium min-w-[160px]">
                    Chứng từ (GBC / UNC)
                  </th>
                  <th className="px-2.5 py-2 font-medium min-w-[130px]">
                    Ngày hoàn thành
                  </th>
                  <th className="px-2.5 py-2 font-medium min-w-[140px]">
                    {isCoPhan ? 'Số Cổ phiếu' : 'Số GCN phần vốn góp'}
                  </th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-200">
                {dossier.thanh_vien.map((tv, idx) => {
                  const mg = dossier.von.menh_gia_co_phan || 10000;
                  const committedShares =
                    tv.so_co_phan || (mg > 0 ? Math.floor((tv.so_von_gop || 0) / mg) : 0);
                  const actualAmount =
                    tv.so_von_thuc_gop !== undefined ? tv.so_von_thuc_gop : tv.so_von_gop || 0;
                  const actualShares =
                    tv.so_co_phan_thuc_tt !== undefined
                      ? tv.so_co_phan_thuc_tt
                      : committedShares;

                  return (
                    <tr key={tv.id} className="align-top">
                      <td className="px-2.5 py-2.5 font-mono text-slate-400">{idx + 1}</td>
                      <td className="px-2.5 py-2.5">
                        <div className="font-medium text-slate-900">
                          {tv.ho_ten || '(Chưa nhập tên)'}
                        </div>
                        <div className="text-[11px] text-slate-500 font-mono">
                          {tv.ty_le_gop_von}% vốn
                        </div>
                      </td>
                      <td className="px-2.5 py-2.5 text-right font-mono tabular-nums text-slate-700">
                        {isCoPhan
                          ? `${formatVietnameseNumber(committedShares)} CP`
                          : formatVietnameseNumber(tv.so_von_gop || 0)}
                      </td>
                      <td className="px-2.5 py-2">
                        {isCoPhan ? (
                          <input
                            type="number"
                            min={0}
                            className={`${compactInputCls} font-mono tabular-nums text-right`}
                            value={actualShares}
                            onChange={(e) =>
                              updateMemberField(
                                tv.id,
                                'so_co_phan_thuc_tt',
                                Number(e.target.value) || 0
                              )
                            }
                          />
                        ) : (
                          <input
                            type="number"
                            min={0}
                            className={`${compactInputCls} font-mono tabular-nums text-right`}
                            value={actualAmount}
                            onChange={(e) =>
                              updateMemberField(
                                tv.id,
                                'so_von_thuc_gop',
                                Number(e.target.value) || 0
                              )
                            }
                          />
                        )}
                      </td>
                      <td className="px-2.5 py-2">
                        <input
                          type="text"
                          className={compactInputCls}
                          placeholder="Chuyển khoản"
                          value={tv.hinh_thuc_gop ?? 'Chuyển khoản'}
                          onChange={(e) =>
                            updateMemberField(tv.id, 'hinh_thuc_gop', e.target.value)
                          }
                        />
                      </td>
                      <td className="px-2.5 py-2">
                        <input
                          type="text"
                          className={compactInputCls}
                          placeholder="VD: GBC số 01 ngày 15/12/2026"
                          value={tv.chung_tu_gop_von || ''}
                          onChange={(e) =>
                            updateMemberField(tv.id, 'chung_tu_gop_von', e.target.value)
                          }
                        />
                      </td>
                      <td className="px-2.5 py-2">
                        <input
                          type="date"
                          className={compactInputCls}
                          value={tv.ngay_hoan_thanh_gop || ''}
                          onChange={(e) =>
                            updateMemberField(tv.id, 'ngay_hoan_thanh_gop', e.target.value)
                          }
                        />
                      </td>
                      <td className="px-2.5 py-2">
                        <input
                          type="text"
                          className={`${compactInputCls} font-mono`}
                          placeholder={isCoPhan ? '01/2026/CP' : '01/2026/GCN-PVG'}
                          value={tv.so_gcn_von_gop || ''}
                          onChange={(e) =>
                            updateMemberField(tv.id, 'so_gcn_von_gop', e.target.value)
                          }
                        />
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        )}
      </div>
    </div>
  );
};

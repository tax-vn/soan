import React from 'react';
import { Printer, X } from 'lucide-react';
import type { HoSoKhachHang } from '../types/dossier';
import type { KetQuaTinhBangLuongNam, ThongTinBangLuongNam } from '../types/payroll';
import {
  displayChamCongCode,
  formatVnd,
  getDayOfWeek,
  getDaysInMonth,
  getWeekdayShortLabel,
} from '../utils/payrollEngine';

export type PayrollPrintMode =
  | { type: 'TIMESHEET'; month: number }
  | { type: 'PAYROLL'; month: number }
  | { type: 'ANNUAL_SUMMARY' };

interface PayrollPrintViewProps {
  dossier: HoSoKhachHang;
  config: ThongTinBangLuongNam;
  result: KetQuaTinhBangLuongNam;
  mode: PayrollPrintMode;
  onClose: () => void;
}

function formatVietnameseDate(iso: string): string {
  const match = iso.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (!match) return 'Ngày ...... tháng ...... năm ......';
  return `Ngày ${match[3]} tháng ${match[2]} năm ${match[1]}`;
}

export const PayrollPrintView: React.FC<PayrollPrintViewProps> = ({
  dossier,
  config,
  result,
  mode,
  onClose,
}) => {
  const companyName = (
    dossier.doanh_nghiep.ten_cong_ty ||
    dossier.ten_hien_thi ||
    'DOANH NGHIỆP'
  ).toUpperCase();
  const mst = dossier.doanh_nghiep.ma_so_doanh_nghiep || '';
  const address = [
    dossier.doanh_nghiep.so_nha_duong,
    dossier.doanh_nghiep.xa_phuong,
    dossier.doanh_nghiep.tinh_thanh_pho,
  ]
    .filter(Boolean)
    .join(', ');
  const gdName = dossier.nguoi_dai_dien?.[0]?.ho_ten || '';
  const kttName = dossier.thue_ke_toan?.ho_ten_ke_toan_truong || '';
  const lapDate = formatVietnameseDate(config.ngay_lap || new Date().toISOString().slice(0, 10));

  const handlePrint = () => {
    window.print();
  };

  return (
    <div className="space-y-4">
      {/* Thanh công cụ xem trước — tự ẩn khi in */}
      <div className="no-print flex flex-wrap items-center justify-between gap-3 rounded-lg border border-slate-200 bg-white px-4 py-3">
        <div>
          <h3 className="font-display text-sm font-semibold text-slate-900">
            Xem trước bản in / Xuất PDF (Khổ giấy A4 ngang)
          </h3>
          <p className="text-xs text-slate-500 mt-0.5">
            Khi hộp thoại in mở ra, chọn <strong>Lưu dưới dạng PDF (Save as PDF)</strong> và kiểm tra hướng giấy <strong>Ngang (Landscape)</strong>.
          </p>
        </div>
        <div className="flex items-center gap-2">
          <button
            type="button"
            onClick={handlePrint}
            className="inline-flex items-center gap-1.5 rounded-md bg-[#1E3A5F] px-3.5 py-2 text-xs font-medium text-white hover:bg-[#162C49] cursor-pointer"
          >
            <Printer className="h-3.5 w-3.5" />
            In / Lưu PDF ngay
          </button>
          <button
            type="button"
            onClick={onClose}
            className="inline-flex items-center gap-1 rounded-md border border-slate-300 bg-white px-3 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 cursor-pointer"
          >
            <X className="h-3.5 w-3.5" />
            Đóng xem trước
          </button>
        </div>
      </div>

      {/* Khung chứng từ A4 ngang */}
      <div className="print-only-container payroll-print-sheet overflow-x-auto rounded-lg border border-slate-200 bg-white p-6">
        {/* Tiêu đề đơn vị + Số hiệu mẫu */}
        <div className="flex items-start justify-between gap-4 border-b border-slate-300 pb-3 mb-4 text-xs">
          <div>
            <div className="font-bold text-slate-900 text-sm">{companyName}</div>
            {mst && <div className="text-slate-700 mt-0.5">Mã số thuế: {mst}</div>}
            {address && <div className="text-slate-700">Địa chỉ: {address}</div>}
          </div>
          <div className="text-right shrink-0">
            <div className="font-bold text-slate-900">
              {mode.type === 'TIMESHEET'
                ? 'Mẫu số: 01a - LĐTL'
                : mode.type === 'PAYROLL'
                  ? 'Mẫu số: 02 - LĐTL'
                  : 'BÁO CÁO TỔNG HỢP LƯƠNG NĂM'}
            </div>
            <div className="italic text-slate-600">
              (Ban hành theo Chế độ kế toán doanh nghiệp Việt Nam)
            </div>
          </div>
        </div>

        {/* 1. BẢNG CHẤM CÔNG THÁNG */}
        {mode.type === 'TIMESHEET' && (() => {
          const m = mode.month;
          const days = getDaysInMonth(config.nam, m);
          const mObj = result.months[m - 1];
          const tsMap = result.timesheetsByMonth[m] || {};
          return (
            <div>
              <div className="text-center mb-4">
                <h2 className="text-base font-bold uppercase text-slate-900">
                  BẢNG CHẤM CÔNG THÁNG {String(m).padStart(2, '0')} NĂM {config.nam}
                </h2>
                <div className="text-xs italic text-slate-600 mt-0.5">
                  Công chuẩn tháng: {mObj.cong_chuan} ngày · Ký hiệu: X = 1 công, X/2 = 0,5 công, L = Nghỉ lễ, P = Nghỉ phép, KL = Không lương
                </div>
              </div>

              <table className="w-full border-collapse text-[10px]">
                <thead>
                  <tr className="bg-slate-50">
                    <th rowSpan={2} className="border border-slate-400 px-1 py-1 text-center">STT</th>
                    <th rowSpan={2} className="border border-slate-400 px-1.5 py-1 text-left">Họ và tên</th>
                    <th rowSpan={2} className="border border-slate-400 px-1.5 py-1 text-left">Chức danh</th>
                    {Array.from({ length: days }, (_, i) => i + 1).map((d) => (
                      <th key={d} className="border border-slate-400 px-0.5 py-0.5 text-center font-mono">
                        {d}
                      </th>
                    ))}
                    <th rowSpan={2} className="border border-slate-400 px-1 py-1 text-center">Công làm</th>
                    <th rowSpan={2} className="border border-slate-400 px-1 py-1 text-center">Lễ</th>
                    <th rowSpan={2} className="border border-slate-400 px-1 py-1 text-center">Phép</th>
                    <th rowSpan={2} className="border border-slate-400 px-1 py-1 text-center">KL</th>
                    <th rowSpan={2} className="border border-slate-400 px-1 py-1 text-center font-bold">Tổng công</th>
                  </tr>
                  <tr className="bg-slate-50 text-[9px] text-slate-600">
                    {Array.from({ length: days }, (_, i) => i + 1).map((d) => (
                      <th key={d} className="border border-slate-400 px-0.5 py-0.5 text-center font-normal">
                        {getWeekdayShortLabel(getDayOfWeek(config.nam, m, d))}
                      </th>
                    ))}
                  </tr>
                </thead>
                <tbody>
                  {config.nhan_su.map((emp, idx) => {
                    const s = tsMap[emp.id];
                    return (
                      <tr key={emp.id}>
                        <td className="border border-slate-400 px-1 py-1 text-center font-mono">{idx + 1}</td>
                        <td className="border border-slate-400 px-1.5 py-1 font-medium whitespace-nowrap">{emp.ho_ten}</td>
                        <td className="border border-slate-400 px-1.5 py-1 whitespace-nowrap">{emp.chuc_danh}</td>
                        {Array.from({ length: days }, (_, i) => (
                          <td key={i} className="border border-slate-400 px-0.5 py-1 text-center font-mono">
                            {s ? displayChamCongCode(s.codes[i] || '') : ''}
                          </td>
                        ))}
                        <td className="border border-slate-400 px-1 py-1 text-right font-mono tabular-nums">{s?.cong_di_lam ?? 0}</td>
                        <td className="border border-slate-400 px-1 py-1 text-right font-mono tabular-nums">{s?.cong_le ?? 0}</td>
                        <td className="border border-slate-400 px-1 py-1 text-right font-mono tabular-nums">{s?.cong_phep ?? 0}</td>
                        <td className="border border-slate-400 px-1 py-1 text-right font-mono tabular-nums">{s?.nghi_khong_luong ?? 0}</td>
                        <td className="border border-slate-400 px-1 py-1 text-right font-mono font-bold tabular-nums">{s?.tong_cong_huong_luong ?? 0}</td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>

              <div className="mt-6 grid grid-cols-3 gap-4 text-center text-xs">
                <div>
                  <div className="font-bold uppercase">Người chấm công</div>
                  <div className="italic text-slate-600">(Ký, ghi rõ họ tên)</div>
                  <div className="mt-12 font-semibold">{config.nguoi_lap_bieu}</div>
                </div>
                <div>
                  <div className="font-bold uppercase">Phụ trách bộ phận</div>
                  <div className="italic text-slate-600">(Ký, ghi rõ họ tên)</div>
                  <div className="mt-12 font-semibold">{kttName}</div>
                </div>
                <div>
                  <div className="italic text-slate-600 mb-0.5">{lapDate}</div>
                  <div className="font-bold uppercase">Giám đốc</div>
                  <div className="italic text-slate-600">(Ký, họ tên, đóng dấu)</div>
                  <div className="mt-10 font-semibold">{gdName}</div>
                </div>
              </div>
            </div>
          );
        })()}

        {/* 2. BẢNG LƯƠNG THÁNG 1..12 HOẶC THÁNG 13 */}
        {mode.type === 'PAYROLL' && (() => {
          const data =
            mode.month === 13 && result.month13
              ? result.month13
              : result.months[Math.max(0, Math.min(11, mode.month - 1))];
          const isM13 = data.month === 13;

          return (
            <div>
              <div className="text-center mb-4">
                <h2 className="text-base font-bold uppercase text-slate-900">
                  {isM13
                    ? `BẢNG THANH TOÁN LƯƠNG THÁNG 13 NĂM ${config.nam}`
                    : `BẢNG THANH TOÁN TIỀN LƯƠNG THÁNG ${String(data.month).padStart(2, '0')} NĂM ${config.nam}`}
                </h2>
                <div className="text-xs italic text-slate-600 mt-0.5">
                  Đơn vị tính: Đồng Việt Nam (VNĐ)
                </div>
              </div>

              <table className="w-full border-collapse text-[10px]">
                <thead>
                  <tr className="bg-slate-50">
                    <th className="border border-slate-400 px-1 py-1.5 text-center">STT</th>
                    <th className="border border-slate-400 px-1.5 py-1.5 text-left">Họ và tên</th>
                    <th className="border border-slate-400 px-1.5 py-1.5 text-left">Chức danh</th>
                    <th className="border border-slate-400 px-1.5 py-1.5 text-right">
                      {isM13 ? 'Số tháng' : 'Công TT'}
                    </th>
                    <th className="border border-slate-400 px-1.5 py-1.5 text-right">
                      {isM13 ? 'Lương T13' : 'Lương cơ bản'}
                    </th>
                    {!isM13 && (
                      <th className="border border-slate-400 px-1.5 py-1.5 text-right">Lương theo công</th>
                    )}
                    <th className="border border-slate-400 px-1.5 py-1.5 text-right">
                      {isM13 ? 'Thưởng / ĐC' : 'Phụ cấp & Thưởng'}
                    </th>
                    <th className="border border-slate-400 px-1.5 py-1.5 text-right font-bold">Tổng thu nhập</th>
                    {!isM13 && (
                      <th className="border border-slate-400 px-1.5 py-1.5 text-right">BHXH NLĐ</th>
                    )}
                    <th className="border border-slate-400 px-1.5 py-1.5 text-right">Thuế TNCN</th>
                    <th className="border border-slate-400 px-1.5 py-1.5 text-right font-bold">Thực lĩnh (Net)</th>
                    {!isM13 && (
                      <th className="border border-slate-400 px-1.5 py-1.5 text-right">BHXH DN</th>
                    )}
                    <th className="border border-slate-400 px-1.5 py-1.5 text-right font-bold">Tổng CP DN</th>
                    <th className="border border-slate-400 px-1.5 py-1.5 text-center">Ký nhận</th>
                  </tr>
                </thead>
                <tbody>
                  {data.rows.map((row, idx) => (
                    <tr key={row.emp.id}>
                      <td className="border border-slate-400 px-1 py-1 text-center font-mono">{idx + 1}</td>
                      <td className="border border-slate-400 px-1.5 py-1 font-medium whitespace-nowrap">{row.emp.ho_ten}</td>
                      <td className="border border-slate-400 px-1.5 py-1 whitespace-nowrap">{row.emp.chuc_danh}</td>
                      <td className="border border-slate-400 px-1.5 py-1 text-right font-mono tabular-nums">
                        {row.tong_cong_huong_luong}
                      </td>
                      <td className="border border-slate-400 px-1.5 py-1 text-right font-mono tabular-nums">
                        {formatVnd(row.luong_co_ban)}
                      </td>
                      {!isM13 && (
                        <td className="border border-slate-400 px-1.5 py-1 text-right font-mono tabular-nums">
                          {formatVnd(row.luong_theo_cong)}
                        </td>
                      )}
                      <td className="border border-slate-400 px-1.5 py-1 text-right font-mono tabular-nums">
                        {formatVnd(isM13 ? row.thuong_them : row.tong_phu_cap + row.thuong_them)}
                      </td>
                      <td className="border border-slate-400 px-1.5 py-1 text-right font-mono font-semibold tabular-nums">
                        {formatVnd(row.tong_thu_nhap)}
                      </td>
                      {!isM13 && (
                        <td className="border border-slate-400 px-1.5 py-1 text-right font-mono tabular-nums">
                          {formatVnd(row.tong_bh_nld)}
                        </td>
                      )}
                      <td className="border border-slate-400 px-1.5 py-1 text-right font-mono tabular-nums">
                        {formatVnd(row.thue_tncn)}
                      </td>
                      <td className="border border-slate-400 px-1.5 py-1 text-right font-mono font-semibold tabular-nums">
                        {formatVnd(row.thuc_linh)}
                      </td>
                      {!isM13 && (
                        <td className="border border-slate-400 px-1.5 py-1 text-right font-mono tabular-nums">
                          {formatVnd(row.tong_bh_dn)}
                        </td>
                      )}
                      <td className="border border-slate-400 px-1.5 py-1 text-right font-mono font-semibold tabular-nums">
                        {formatVnd(row.tong_chi_phi_dn)}
                      </td>
                      <td className="border border-slate-400 px-2 py-1" />
                    </tr>
                  ))}
                  <tr className="bg-slate-50 font-bold">
                    <td colSpan={4} className="border border-slate-400 px-1.5 py-1.5 text-center uppercase">
                      Tổng cộng
                    </td>
                    <td className="border border-slate-400 px-1.5 py-1.5 text-right font-mono tabular-nums">
                      {formatVnd(data.totals.luong_co_ban)}
                    </td>
                    {!isM13 && (
                      <td className="border border-slate-400 px-1.5 py-1.5 text-right font-mono tabular-nums">
                        {formatVnd(data.totals.luong_theo_cong)}
                      </td>
                    )}
                    <td className="border border-slate-400 px-1.5 py-1.5 text-right font-mono tabular-nums">
                      {formatVnd(
                        isM13
                          ? data.totals.thuong_them
                          : data.totals.tong_phu_cap + data.totals.thuong_them
                      )}
                    </td>
                    <td className="border border-slate-400 px-1.5 py-1.5 text-right font-mono tabular-nums">
                      {formatVnd(data.totals.tong_thu_nhap)}
                    </td>
                    {!isM13 && (
                      <td className="border border-slate-400 px-1.5 py-1.5 text-right font-mono tabular-nums">
                        {formatVnd(data.totals.tong_bh_nld)}
                      </td>
                    )}
                    <td className="border border-slate-400 px-1.5 py-1.5 text-right font-mono tabular-nums">
                      {formatVnd(data.totals.thue_tncn)}
                    </td>
                    <td className="border border-slate-400 px-1.5 py-1.5 text-right font-mono tabular-nums">
                      {formatVnd(data.totals.thuc_linh)}
                    </td>
                    {!isM13 && (
                      <td className="border border-slate-400 px-1.5 py-1.5 text-right font-mono tabular-nums">
                        {formatVnd(data.totals.tong_bh_dn)}
                      </td>
                    )}
                    <td className="border border-slate-400 px-1.5 py-1.5 text-right font-mono tabular-nums">
                      {formatVnd(data.totals.tong_chi_phi_dn)}
                    </td>
                    <td className="border border-slate-400 px-1.5 py-1.5" />
                  </tr>
                </tbody>
              </table>

              <div className="mt-6 grid grid-cols-3 gap-4 text-center text-xs">
                <div>
                  <div className="font-bold uppercase">Người lập biểu</div>
                  <div className="italic text-slate-600">(Ký, ghi rõ họ tên)</div>
                  <div className="mt-12 font-semibold">{config.nguoi_lap_bieu}</div>
                </div>
                <div>
                  <div className="font-bold uppercase">Kế toán trưởng</div>
                  <div className="italic text-slate-600">(Ký, ghi rõ họ tên)</div>
                  <div className="mt-12 font-semibold">{kttName}</div>
                </div>
                <div>
                  <div className="italic text-slate-600 mb-0.5">{lapDate}</div>
                  <div className="font-bold uppercase">Giám đốc</div>
                  <div className="italic text-slate-600">(Ký, họ tên, đóng dấu)</div>
                  <div className="mt-10 font-semibold">{gdName}</div>
                </div>
              </div>
            </div>
          );
        })()}

        {/* 3. BẢNG TỔNG HỢP TIỀN LƯƠNG CẢ NĂM */}
        {mode.type === 'ANNUAL_SUMMARY' && (
          <div>
            <div className="text-center mb-4">
              <h2 className="text-base font-bold uppercase text-slate-900">
                BẢNG TỔNG HỢP TIỀN LƯƠNG, BẢO HIỂM VÀ THUẾ TNCN NĂM {config.nam}
              </h2>
              <div className="text-xs italic text-slate-600 mt-0.5">
                Đơn vị tính: Đồng Việt Nam (VNĐ) · Ngân sách mục tiêu:{' '}
                {formatVnd(result.grandTotals.muc_tieu)} VNĐ (
                {config.che_do_muc_tieu === 'TONG_GROSS' ? 'Tổng Gross' : 'Tổng chi phí DN'})
              </div>
            </div>

            <div className="text-xs font-bold uppercase text-slate-800 mb-1.5">
              I. Tổng hợp cả năm theo từng nhân sự
            </div>
            <table className="w-full border-collapse text-[10px] mb-5">
              <thead>
                <tr className="bg-slate-50">
                  <th className="border border-slate-400 px-1 py-1.5 text-center">STT</th>
                  <th className="border border-slate-400 px-1.5 py-1.5 text-left">Họ và tên</th>
                  <th className="border border-slate-400 px-1.5 py-1.5 text-left">CCCD / MST</th>
                  <th className="border border-slate-400 px-1.5 py-1.5 text-left">Chức danh</th>
                  <th className="border border-slate-400 px-1 py-1.5 text-right">Tháng</th>
                  <th className="border border-slate-400 px-1.5 py-1.5 text-right">Tổng thu nhập</th>
                  <th className="border border-slate-400 px-1.5 py-1.5 text-right">Lương T13</th>
                  <th className="border border-slate-400 px-1.5 py-1.5 text-right">BHXH NLĐ</th>
                  <th className="border border-slate-400 px-1.5 py-1.5 text-right">Thuế TNCN</th>
                  <th className="border border-slate-400 px-1.5 py-1.5 text-right">Thực lĩnh</th>
                  <th className="border border-slate-400 px-1.5 py-1.5 text-right">BHXH DN</th>
                  <th className="border border-slate-400 px-1.5 py-1.5 text-right font-bold">Tổng CP DN</th>
                </tr>
              </thead>
              <tbody>
                {result.byEmployee.map((item, idx) => (
                  <tr key={item.emp.id}>
                    <td className="border border-slate-400 px-1 py-1 text-center font-mono">{idx + 1}</td>
                    <td className="border border-slate-400 px-1.5 py-1 font-medium whitespace-nowrap">{item.emp.ho_ten}</td>
                    <td className="border border-slate-400 px-1.5 py-1 font-mono whitespace-nowrap">
                      {item.emp.so_cccd || item.emp.ma_so_thue || '—'}
                    </td>
                    <td className="border border-slate-400 px-1.5 py-1 whitespace-nowrap">{item.emp.chuc_danh}</td>
                    <td className="border border-slate-400 px-1 py-1 text-right font-mono">{item.so_thang_lam_viec}</td>
                    <td className="border border-slate-400 px-1.5 py-1 text-right font-mono tabular-nums">{formatVnd(item.tong_thu_nhap)}</td>
                    <td className="border border-slate-400 px-1.5 py-1 text-right font-mono tabular-nums">{formatVnd(item.luong_thang_13)}</td>
                    <td className="border border-slate-400 px-1.5 py-1 text-right font-mono tabular-nums">{formatVnd(item.tong_bh_nld)}</td>
                    <td className="border border-slate-400 px-1.5 py-1 text-right font-mono tabular-nums">{formatVnd(item.tong_thue_tncn)}</td>
                    <td className="border border-slate-400 px-1.5 py-1 text-right font-mono tabular-nums">{formatVnd(item.tong_thuc_linh)}</td>
                    <td className="border border-slate-400 px-1.5 py-1 text-right font-mono tabular-nums">{formatVnd(item.tong_bh_dn)}</td>
                    <td className="border border-slate-400 px-1.5 py-1 text-right font-mono font-semibold tabular-nums">{formatVnd(item.tong_chi_phi_dn)}</td>
                  </tr>
                ))}
                <tr className="bg-slate-50 font-bold">
                  <td colSpan={5} className="border border-slate-400 px-1.5 py-1.5 text-center uppercase">Tổng cộng cả năm</td>
                  <td className="border border-slate-400 px-1.5 py-1.5 text-right font-mono tabular-nums">{formatVnd(result.grandTotals.tong_thu_nhap)}</td>
                  <td className="border border-slate-400 px-1.5 py-1.5 text-right font-mono tabular-nums">{formatVnd(result.month13?.totals.tong_thu_nhap ?? 0)}</td>
                  <td className="border border-slate-400 px-1.5 py-1.5 text-right font-mono tabular-nums">{formatVnd(result.grandTotals.tong_bh_nld)}</td>
                  <td className="border border-slate-400 px-1.5 py-1.5 text-right font-mono tabular-nums">{formatVnd(result.grandTotals.tong_thue_tncn)}</td>
                  <td className="border border-slate-400 px-1.5 py-1.5 text-right font-mono tabular-nums">{formatVnd(result.grandTotals.tong_thuc_linh)}</td>
                  <td className="border border-slate-400 px-1.5 py-1.5 text-right font-mono tabular-nums">{formatVnd(result.grandTotals.tong_bh_dn)}</td>
                  <td className="border border-slate-400 px-1.5 py-1.5 text-right font-mono tabular-nums">{formatVnd(result.grandTotals.tong_chi_phi_dn)}</td>
                </tr>
              </tbody>
            </table>

            <div className="mt-6 grid grid-cols-3 gap-4 text-center text-xs">
              <div>
                <div className="font-bold uppercase">Người lập biểu</div>
                <div className="italic text-slate-600">(Ký, ghi rõ họ tên)</div>
                <div className="mt-12 font-semibold">{config.nguoi_lap_bieu}</div>
              </div>
              <div>
                <div className="font-bold uppercase">Kế toán trưởng</div>
                <div className="italic text-slate-600">(Ký, ghi rõ họ tên)</div>
                <div className="mt-12 font-semibold">{kttName}</div>
              </div>
              <div>
                <div className="italic text-slate-600 mb-0.5">{lapDate}</div>
                <div className="font-bold uppercase">Giám đốc</div>
                <div className="italic text-slate-600">(Ký, họ tên, đóng dấu)</div>
                <div className="mt-10 font-semibold">{gdName}</div>
              </div>
            </div>
          </div>
        )}
      </div>
    </div>
  );
};

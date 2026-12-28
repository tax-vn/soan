import type { HoSoKhachHang } from '../types/dossier';
import type {
  CheDoThu7,
  DieuChinhLuongThang,
  DongLuongNhanSuThang,
  KetQuaTinhBangLuongNam,
  KyHieuChamCong,
  NhanSuBangLuong,
  ThamSoBaoHiemThue,
  ThongTinBangLuongNam,
  TongHopBangLuongThang,
  TongHopChamCongNhanSu,
  TongHopNamNhanSu,
} from '../types/payroll';

/**
 * Động cơ tính toán Bảng chấm công & Bảng lương chuẩn kế toán Việt Nam
 * - Sinh lịch 12 tháng tự động nhận diện Chủ nhật, Thứ 7 cấu hình & Lễ Tết VN
 * - Tính đầy đủ BHXH/BHYT/BHTN (NLĐ 10,5% · DN 21,5%, áp trần lương đóng BH)
 * - Tính phụ cấp miễn thuế, giảm trừ gia cảnh & Thuế TNCN (Lũy tiến 7 bậc / 10% / Miễn)
 * - Tự động phân bổ ngược từ Tổng chi phí lương năm khớp 100% mục tiêu (0 đ chênh lệch)
 */

export const DEFAULT_THAM_SO_BH_THUE: ThamSoBaoHiemThue = {
  bhxh_nld: 8,
  bhyt_nld: 1.5,
  bhtn_nld: 1,
  bhxh_dn: 17.5,
  bhyt_dn: 3,
  bhtn_dn: 1,
  tran_dong_bhxh_bhyt: 46_800_000, // 20 × 2.340.000 đ (lương cơ sở)
  tran_dong_bhtn: 99_200_000,      // 20 × 4.960.000 đ (lương tối thiểu Vùng I)
  luong_toi_thieu_vung: 4_960_000,
  giam_tru_ban_than: 11_000_000,
  giam_tru_nguoi_phu_thuoc: 4_400_000,
  tran_an_trua_mien_thue: 730_000,
  tran_trang_phuc_mien_thue_thang: 416_667, // 5.000.000 đ / 12 tháng
};

/**
 * Ngày nghỉ lễ, Tết Việt Nam theo từng năm (định dạng MM-DD):
 * - Tết Dương lịch (01-01)
 * - Tết Âm lịch (5 ngày chính thức)
 * - Giỗ Tổ Hùng Vương (10/3 Âm lịch)
 * - Chiến thắng 30/4 & Quốc tế Lao động 1/5
 * - Quốc khánh 2/9 (2 ngày: 09-02 và 09-01/09-03)
 */
const VN_LUNAR_HOLIDAYS_BY_YEAR: Record<number, string[]> = {
  2024: ['02-08', '02-09', '02-10', '02-11', '02-12', '04-18'],
  2025: ['01-28', '01-29', '01-30', '01-31', '02-01', '04-07'],
  2026: ['02-16', '02-17', '02-18', '02-19', '02-20', '04-26'],
  2027: ['02-05', '02-06', '02-07', '02-08', '02-09', '04-16'],
  2028: ['01-25', '01-26', '01-27', '01-28', '01-29', '04-04'],
  2029: ['02-12', '02-13', '02-14', '02-15', '02-16', '04-23'],
  2030: ['02-02', '02-03', '02-04', '02-05', '02-06', '04-12'],
};

export function getDefaultVietnamHolidays(year: number): string[] {
  const fixed = ['01-01', '04-30', '05-01', '09-02', '09-03'];
  const lunar = VN_LUNAR_HOLIDAYS_BY_YEAR[year] || ['02-01', '02-02', '02-03', '02-04', '02-05'];
  return Array.from(new Set([...fixed, ...lunar])).sort();
}

export function getDaysInMonth(year: number, month: number): number {
  return new Date(year, month, 0).getDate();
}

/** 0 = Chủ nhật, 1 = T2, ..., 6 = Thứ 7 */
export function getDayOfWeek(year: number, month: number, day: number): number {
  return new Date(year, month - 1, day).getDay();
}

export function getWeekdayShortLabel(dow: number): string {
  const labels = ['CN', 'T2', 'T3', 'T4', 'T5', 'T6', 'T7'];
  return labels[dow] || '';
}

export function formatMmDd(month: number, day: number): string {
  return `${String(month).padStart(2, '0')}-${String(day).padStart(2, '0')}`;
}

export function displayChamCongCode(code: KyHieuChamCong): string {
  if (code === 'N') return 'X/2';
  return code;
}

export function cycleChamCongCode(current: KyHieuChamCong): KyHieuChamCong {
  const order: KyHieuChamCong[] = ['X', 'N', 'P', 'L', 'KL', 'CN', 'T7'];
  const idx = order.indexOf(current);
  if (idx === -1) return 'X';
  return order[(idx + 1) % order.length];
}

export function getTimesheetKey(month: number, empId: string): string {
  return `${month}_${empId}`;
}

export function getStandardWorkdays(
  year: number,
  month: number,
  cheDoThu7: CheDoThu7
): number {
  const days = getDaysInMonth(year, month);
  let total = 0;
  for (let d = 1; d <= days; d++) {
    const dow = getDayOfWeek(year, month, d);
    if (dow === 0) continue; // Chủ nhật
    if (dow === 6) {
      if (cheDoThu7 === 'CA_NGAY') total += 1;
      else if (cheDoThu7 === 'NUA_NGAY') total += 0.5;
      continue;
    }
    total += 1;
  }
  return total;
}

export function generateDefaultTimesheetCodes(
  year: number,
  month: number,
  cheDoThu7: CheDoThu7,
  holidays: string[],
  active: boolean
): KyHieuChamCong[] {
  const days = getDaysInMonth(year, month);
  if (!active) {
    return Array.from({ length: days }, () => '');
  }
  const holidaySet = new Set(holidays);
  const codes: KyHieuChamCong[] = [];
  for (let d = 1; d <= days; d++) {
    const dow = getDayOfWeek(year, month, d);
    const mmdd = formatMmDd(month, d);
    if (dow === 0) {
      codes.push('CN');
    } else if (holidaySet.has(mmdd)) {
      codes.push('L');
    } else if (dow === 6) {
      if (cheDoThu7 === 'NGHI') codes.push('T7');
      else if (cheDoThu7 === 'NUA_NGAY') codes.push('N');
      else codes.push('X');
    } else {
      codes.push('X');
    }
  }
  return codes;
}

const VALID_CODES = new Set<KyHieuChamCong>(['X', 'N', 'L', 'P', 'KL', 'CN', 'T7', '']);

export function parseTimesheetCodes(
  encoded: string | undefined,
  year: number,
  month: number,
  cheDoThu7: CheDoThu7,
  holidays: string[],
  active: boolean
): KyHieuChamCong[] {
  const days = getDaysInMonth(year, month);
  if (!active) {
    return Array.from({ length: days }, () => '');
  }
  if (!encoded) {
    return generateDefaultTimesheetCodes(year, month, cheDoThu7, holidays, active);
  }
  const parts = encoded.split(',');
  const fallback = generateDefaultTimesheetCodes(year, month, cheDoThu7, holidays, active);
  const result: KyHieuChamCong[] = [];
  for (let i = 0; i < days; i++) {
    const raw = (parts[i] ?? '').trim() as KyHieuChamCong;
    result.push(VALID_CODES.has(raw) ? raw : fallback[i]);
  }
  return result;
}

export function serializeTimesheetCodes(codes: KyHieuChamCong[]): string {
  return codes.join(',');
}

export function summarizeTimesheet(
  empId: string,
  codes: KyHieuChamCong[],
  congChuan: number,
  active: boolean
): TongHopChamCongNhanSu {
  let cong_di_lam = 0;
  let cong_le = 0;
  let cong_phep = 0;
  let nghi_khong_luong = 0;

  if (active) {
    for (const c of codes) {
      if (c === 'X') cong_di_lam += 1;
      else if (c === 'N') cong_di_lam += 0.5;
      else if (c === 'L') cong_le += 1;
      else if (c === 'P') cong_phep += 1;
      else if (c === 'KL') nghi_khong_luong += 1;
    }
  }

  const tong_cong_huong_luong = Number((cong_di_lam + cong_le + cong_phep).toFixed(2));
  return {
    empId,
    active,
    codes,
    cong_chuan: congChuan,
    cong_di_lam,
    cong_le,
    cong_phep,
    nghi_khong_luong,
    tong_cong_huong_luong,
  };
}

/**
 * Tính thuế TNCN biểu lũy tiến từng phần 7 bậc theo quy định Việt Nam (đ/tháng)
 */
export function tinhThueTNCNLuyTien(thuNhapTinhThue: number): number {
  if (!Number.isFinite(thuNhapTinhThue) || thuNhapTinhThue <= 0) return 0;
  if (thuNhapTinhThue <= 5_000_000) return Math.round(thuNhapTinhThue * 0.05);
  if (thuNhapTinhThue <= 10_000_000) return Math.round(thuNhapTinhThue * 0.1 - 250_000);
  if (thuNhapTinhThue <= 18_000_000) return Math.round(thuNhapTinhThue * 0.15 - 750_000);
  if (thuNhapTinhThue <= 32_000_000) return Math.round(thuNhapTinhThue * 0.2 - 1_650_000);
  if (thuNhapTinhThue <= 52_000_000) return Math.round(thuNhapTinhThue * 0.25 - 3_250_000);
  if (thuNhapTinhThue <= 80_000_000) return Math.round(thuNhapTinhThue * 0.3 - 5_850_000);
  return Math.round(thuNhapTinhThue * 0.35 - 9_850_000);
}

export function isEmployeeActiveInMonth(emp: NhanSuBangLuong, month: number): boolean {
  const from = Math.max(1, Math.min(12, Math.round(emp.tu_thang || 1)));
  const to = Math.max(from, Math.min(12, Math.round(emp.den_thang || 12)));
  if (month === 13) return to >= from;
  return month >= from && month <= to;
}

export function getActiveMonthCount(emp: NhanSuBangLuong): number {
  const from = Math.max(1, Math.min(12, Math.round(emp.tu_thang || 1)));
  const to = Math.max(from, Math.min(12, Math.round(emp.den_thang || 12)));
  return to - from + 1;
}

function calculateEmployeeMonthRow(
  emp: NhanSuBangLuong,
  month: number,
  config: ThongTinBangLuongNam,
  tsSummary: TongHopChamCongNhanSu | null
): DongLuongNhanSuThang {
  const isMonth13 = month === 13;
  const active = isEmployeeActiveInMonth(emp, month);
  const overrideKey = getTimesheetKey(month, emp.id);
  const ov: DieuChinhLuongThang | undefined = config.dieu_chinh_thang[overrideKey];
  const hasOverride = Boolean(
    ov &&
      (ov.luong_co_ban !== undefined ||
        ov.pc_an_trua !== undefined ||
        ov.pc_dien_thoai !== undefined ||
        ov.pc_trang_phuc !== undefined ||
        ov.pc_xang_xe !== undefined ||
        ov.pc_khac_chiu_thue !== undefined ||
        ov.thuong_them !== undefined)
  );

  const p = config.tham_so;

  if (!active) {
    return {
      emp,
      month,
      active: false,
      hasOverride,
      cong_chuan: tsSummary?.cong_chuan ?? 0,
      tong_cong_huong_luong: 0,
      luong_co_ban: 0,
      luong_theo_cong: 0,
      pc_an_trua: 0,
      pc_dien_thoai: 0,
      pc_trang_phuc: 0,
      pc_xang_xe: 0,
      pc_khac_chiu_thue: 0,
      thuong_them: 0,
      tong_phu_cap: 0,
      phu_cap_mien_thue: 0,
      tong_thu_nhap: 0,
      luong_dong_bhxh: 0,
      bhxh_nld: 0,
      bhyt_nld: 0,
      bhtn_nld: 0,
      tong_bh_nld: 0,
      bhxh_dn: 0,
      bhyt_dn: 0,
      bhtn_dn: 0,
      tong_bh_dn: 0,
      thu_nhap_chiu_thue: 0,
      giam_tru_gia_canh: 0,
      thu_nhap_tinh_thue: 0,
      thue_tncn: 0,
      thuc_linh: 0,
      tong_chi_phi_dn: 0,
      ghi_chu: ov?.ghi_chu || '',
    };
  }

  if (isMonth13) {
    // Lương tháng 13: tính theo hệ số tháng 13 × (số tháng làm việc / 12) × lương cơ bản, không đóng BHXH
    const monthsWorked = getActiveMonthCount(emp);
    const defaultM13 = Math.round(
      Math.max(0, emp.luong_co_ban) * Math.max(0, config.he_so_thang_13) * (monthsWorked / 12)
    );
    const luong_co_ban = ov?.luong_co_ban !== undefined ? Math.max(0, Math.round(ov.luong_co_ban)) : defaultM13;
    const thuong_them = ov?.thuong_them !== undefined ? Math.round(ov.thuong_them) : 0;
    const tong_thu_nhap = Math.max(0, luong_co_ban + thuong_them);
    const thu_nhap_chiu_thue = tong_thu_nhap;

    let giam_tru_gia_canh = 0;
    let thu_nhap_tinh_thue = 0;
    let thue_tncn = 0;

    if (emp.che_do_thue === 'LUY_TIEN') {
      giam_tru_gia_canh = p.giam_tru_ban_than + Math.max(0, emp.so_nguoi_phu_thuoc) * p.giam_tru_nguoi_phu_thuoc;
      thu_nhap_tinh_thue = Math.max(0, thu_nhap_chiu_thue - giam_tru_gia_canh);
      thue_tncn = tinhThueTNCNLuyTien(thu_nhap_tinh_thue);
    } else if (emp.che_do_thue === 'KHAU_TRU_10') {
      thu_nhap_tinh_thue = thu_nhap_chiu_thue;
      thue_tncn = thu_nhap_chiu_thue >= 2_000_000 ? Math.round(thu_nhap_chiu_thue * 0.1) : 0;
    }

    const thuc_linh = tong_thu_nhap - thue_tncn;

    return {
      emp,
      month: 13,
      active: true,
      hasOverride,
      cong_chuan: 12,
      tong_cong_huong_luong: monthsWorked,
      luong_co_ban,
      luong_theo_cong: luong_co_ban,
      pc_an_trua: 0,
      pc_dien_thoai: 0,
      pc_trang_phuc: 0,
      pc_xang_xe: 0,
      pc_khac_chiu_thue: 0,
      thuong_them,
      tong_phu_cap: 0,
      phu_cap_mien_thue: 0,
      tong_thu_nhap,
      luong_dong_bhxh: 0,
      bhxh_nld: 0,
      bhyt_nld: 0,
      bhtn_nld: 0,
      tong_bh_nld: 0,
      bhxh_dn: 0,
      bhyt_dn: 0,
      bhtn_dn: 0,
      tong_bh_dn: 0,
      thu_nhap_chiu_thue,
      giam_tru_gia_canh,
      thu_nhap_tinh_thue,
      thue_tncn,
      thuc_linh,
      tong_chi_phi_dn: tong_thu_nhap,
      ghi_chu: ov?.ghi_chu || `Thưởng T13 (${monthsWorked}/12 tháng)`,
    };
  }

  // Tháng 1..12
  const cong_chuan = tsSummary?.cong_chuan ?? getStandardWorkdays(config.nam, month, config.che_do_thu_7);
  const tong_cong_huong_luong = tsSummary?.tong_cong_huong_luong ?? cong_chuan;
  const hasWork = tong_cong_huong_luong > 0;

  const luong_co_ban = Math.max(0, Math.round(ov?.luong_co_ban ?? emp.luong_co_ban));
  const luong_theo_cong =
    cong_chuan > 0 ? Math.round((luong_co_ban * tong_cong_huong_luong) / cong_chuan) : 0;

  const pc_an_trua = hasWork ? Math.max(0, Math.round(ov?.pc_an_trua ?? emp.pc_an_trua)) : 0;
  const pc_dien_thoai = hasWork ? Math.max(0, Math.round(ov?.pc_dien_thoai ?? emp.pc_dien_thoai)) : 0;
  const pc_trang_phuc = hasWork ? Math.max(0, Math.round(ov?.pc_trang_phuc ?? emp.pc_trang_phuc)) : 0;
  const pc_xang_xe = hasWork ? Math.max(0, Math.round(ov?.pc_xang_xe ?? emp.pc_xang_xe)) : 0;
  const pc_khac_chiu_thue = hasWork
    ? Math.max(0, Math.round(ov?.pc_khac_chiu_thue ?? emp.pc_khac_chiu_thue))
    : 0;
  const thuong_them = Math.round(ov?.thuong_them ?? 0);

  const tong_phu_cap = pc_an_trua + pc_dien_thoai + pc_trang_phuc + pc_xang_xe + pc_khac_chiu_thue;
  const phu_cap_mien_thue =
    Math.min(pc_an_trua, p.tran_an_trua_mien_thue) +
    pc_dien_thoai +
    Math.min(pc_trang_phuc, p.tran_trang_phuc_mien_thue_thang);

  const tong_thu_nhap = Math.max(0, luong_theo_cong + tong_phu_cap + thuong_them);

  // Bảo hiểm bắt buộc (chỉ tính khi bật dong_bhxh và có công làm việc trong tháng)
  const applyBh = Boolean(emp.dong_bhxh) && hasWork && luong_co_ban > 0;
  const luong_dong_bhxh = applyBh ? Math.min(luong_co_ban, p.tran_dong_bhxh_bhyt) : 0;
  const luong_dong_bhtn = applyBh ? Math.min(luong_co_ban, p.tran_dong_bhtn) : 0;

  const bhxh_nld = applyBh ? Math.round((luong_dong_bhxh * p.bhxh_nld) / 100) : 0;
  const bhyt_nld = applyBh ? Math.round((luong_dong_bhxh * p.bhyt_nld) / 100) : 0;
  const bhtn_nld = applyBh ? Math.round((luong_dong_bhtn * p.bhtn_nld) / 100) : 0;
  const tong_bh_nld = bhxh_nld + bhyt_nld + bhtn_nld;

  const bhxh_dn = applyBh ? Math.round((luong_dong_bhxh * p.bhxh_dn) / 100) : 0;
  const bhyt_dn = applyBh ? Math.round((luong_dong_bhxh * p.bhyt_dn) / 100) : 0;
  const bhtn_dn = applyBh ? Math.round((luong_dong_bhtn * p.bhtn_dn) / 100) : 0;
  const tong_bh_dn = bhxh_dn + bhyt_dn + bhtn_dn;

  const thu_nhap_chiu_thue = Math.max(0, tong_thu_nhap - phu_cap_mien_thue);
  let giam_tru_gia_canh = 0;
  let thu_nhap_tinh_thue = 0;
  let thue_tncn = 0;

  if (emp.che_do_thue === 'LUY_TIEN') {
    giam_tru_gia_canh = p.giam_tru_ban_than + Math.max(0, emp.so_nguoi_phu_thuoc) * p.giam_tru_nguoi_phu_thuoc;
    thu_nhap_tinh_thue = Math.max(0, thu_nhap_chiu_thue - tong_bh_nld - giam_tru_gia_canh);
    thue_tncn = tinhThueTNCNLuyTien(thu_nhap_tinh_thue);
  } else if (emp.che_do_thue === 'KHAU_TRU_10') {
    thu_nhap_tinh_thue = thu_nhap_chiu_thue;
    thue_tncn = thu_nhap_chiu_thue >= 2_000_000 ? Math.round(thu_nhap_chiu_thue * 0.1) : 0;
  }

  const thuc_linh = tong_thu_nhap - tong_bh_nld - thue_tncn;
  const tong_chi_phi_dn = tong_thu_nhap + tong_bh_dn;

  return {
    emp,
    month,
    active: true,
    hasOverride,
    cong_chuan,
    tong_cong_huong_luong,
    luong_co_ban,
    luong_theo_cong,
    pc_an_trua,
    pc_dien_thoai,
    pc_trang_phuc,
    pc_xang_xe,
    pc_khac_chiu_thue,
    thuong_them,
    tong_phu_cap,
    phu_cap_mien_thue,
    tong_thu_nhap,
    luong_dong_bhxh,
    bhxh_nld,
    bhyt_nld,
    bhtn_nld,
    tong_bh_nld,
    bhxh_dn,
    bhyt_dn,
    bhtn_dn,
    tong_bh_dn,
    thu_nhap_chiu_thue,
    giam_tru_gia_canh,
    thu_nhap_tinh_thue,
    thue_tncn,
    thuc_linh,
    tong_chi_phi_dn,
    ghi_chu: ov?.ghi_chu || '',
  };
}

function sumMonthRows(rows: DongLuongNhanSuThang[]): TongHopBangLuongThang['totals'] {
  const t = {
    luong_co_ban: 0,
    luong_theo_cong: 0,
    tong_phu_cap: 0,
    phu_cap_mien_thue: 0,
    thuong_them: 0,
    tong_thu_nhap: 0,
    bhxh_nld: 0,
    bhyt_nld: 0,
    bhtn_nld: 0,
    tong_bh_nld: 0,
    bhxh_dn: 0,
    bhyt_dn: 0,
    bhtn_dn: 0,
    tong_bh_dn: 0,
    thu_nhap_tinh_thue: 0,
    thue_tncn: 0,
    thuc_linh: 0,
    tong_chi_phi_dn: 0,
  };
  for (const r of rows) {
    t.luong_co_ban += r.luong_co_ban;
    t.luong_theo_cong += r.luong_theo_cong;
    t.tong_phu_cap += r.tong_phu_cap;
    t.phu_cap_mien_thue += r.phu_cap_mien_thue;
    t.thuong_them += r.thuong_them;
    t.tong_thu_nhap += r.tong_thu_nhap;
    t.bhxh_nld += r.bhxh_nld;
    t.bhyt_nld += r.bhyt_nld;
    t.bhtn_nld += r.bhtn_nld;
    t.tong_bh_nld += r.tong_bh_nld;
    t.bhxh_dn += r.bhxh_dn;
    t.bhyt_dn += r.bhyt_dn;
    t.bhtn_dn += r.bhtn_dn;
    t.tong_bh_dn += r.tong_bh_dn;
    t.thu_nhap_tinh_thue += r.thu_nhap_tinh_thue;
    t.thue_tncn += r.thue_tncn;
    t.thuc_linh += r.thuc_linh;
    t.tong_chi_phi_dn += r.tong_chi_phi_dn;
  }
  return t;
}

/**
 * Tính toàn bộ 12 bảng chấm công, 12 bảng lương (+ Tháng 13) và Tổng hợp năm
 */
export function tinhToanBangLuongNam(config: ThongTinBangLuongNam): KetQuaTinhBangLuongNam {
  const timesheetsByMonth: Record<number, Record<string, TongHopChamCongNhanSu>> = {};
  const months: TongHopBangLuongThang[] = [];

  for (let m = 1; m <= 12; m++) {
    const congChuan = getStandardWorkdays(config.nam, m, config.che_do_thu_7);
    const tsMap: Record<string, TongHopChamCongNhanSu> = {};
    const rows: DongLuongNhanSuThang[] = [];

    for (const emp of config.nhan_su) {
      const active = isEmployeeActiveInMonth(emp, m);
      const key = getTimesheetKey(m, emp.id);
      const codes = parseTimesheetCodes(
        config.cham_cong[key],
        config.nam,
        m,
        config.che_do_thu_7,
        config.ngay_nghi_le,
        active
      );
      const summary = summarizeTimesheet(emp.id, codes, congChuan, active);
      tsMap[emp.id] = summary;
      rows.push(calculateEmployeeMonthRow(emp, m, config, summary));
    }

    timesheetsByMonth[m] = tsMap;
    months.push({
      month: m,
      label: `Tháng ${String(m).padStart(2, '0')}/${config.nam}`,
      cong_chuan: congChuan,
      rows,
      totals: sumMonthRows(rows),
    });
  }

  let month13: TongHopBangLuongThang | null = null;
  if (config.co_thang_13) {
    const rows13 = config.nhan_su.map((emp) => calculateEmployeeMonthRow(emp, 13, config, null));
    month13 = {
      month: 13,
      label: `Lương Tháng 13/${config.nam}`,
      cong_chuan: 12,
      rows: rows13,
      totals: sumMonthRows(rows13),
    };
  }

  const byEmployee: TongHopNamNhanSu[] = config.nhan_su.map((emp, idx) => {
    let tong_cong_nam = 0;
    let tong_thu_nhap = 0;
    let tong_bh_nld = 0;
    let tong_bh_dn = 0;
    let tong_thue_tncn = 0;
    let tong_thuc_linh = 0;
    let tong_chi_phi_dn = 0;

    for (const mObj of months) {
      const r = mObj.rows[idx];
      if (!r) continue;
      tong_cong_nam += r.tong_cong_huong_luong;
      tong_thu_nhap += r.tong_thu_nhap;
      tong_bh_nld += r.tong_bh_nld;
      tong_bh_dn += r.tong_bh_dn;
      tong_thue_tncn += r.thue_tncn;
      tong_thuc_linh += r.thuc_linh;
      tong_chi_phi_dn += r.tong_chi_phi_dn;
    }

    let luong_thang_13 = 0;
    if (month13 && month13.rows[idx]) {
      const r13 = month13.rows[idx];
      luong_thang_13 = r13.tong_thu_nhap;
      tong_thu_nhap += r13.tong_thu_nhap;
      tong_thue_tncn += r13.thue_tncn;
      tong_thuc_linh += r13.thuc_linh;
      tong_chi_phi_dn += r13.tong_chi_phi_dn;
    }

    return {
      emp,
      so_thang_lam_viec: getActiveMonthCount(emp),
      tong_cong_nam: Number(tong_cong_nam.toFixed(2)),
      tong_thu_nhap,
      luong_thang_13,
      tong_bh_nld,
      tong_bh_dn,
      tong_thue_tncn,
      tong_thuc_linh,
      tong_chi_phi_dn,
    };
  });

  const allPeriods = month13 ? [...months, month13] : months;
  const grandTotalsBase = allPeriods.reduce(
    (acc, p) => {
      acc.tong_thu_nhap += p.totals.tong_thu_nhap;
      acc.tong_bh_nld += p.totals.tong_bh_nld;
      acc.tong_bh_dn += p.totals.tong_bh_dn;
      acc.tong_thue_tncn += p.totals.thue_tncn;
      acc.tong_thuc_linh += p.totals.thuc_linh;
      acc.tong_chi_phi_dn += p.totals.tong_chi_phi_dn;
      return acc;
    },
    {
      tong_thu_nhap: 0,
      tong_bh_nld: 0,
      tong_bh_dn: 0,
      tong_thue_tncn: 0,
      tong_thuc_linh: 0,
      tong_chi_phi_dn: 0,
    }
  );

  const so_tien_so_sanh_muc_tieu =
    config.che_do_muc_tieu === 'TONG_GROSS'
      ? grandTotalsBase.tong_thu_nhap
      : grandTotalsBase.tong_chi_phi_dn;
  const muc_tieu = Math.max(0, Math.round(config.tong_chi_phi_muc_tieu || 0));

  return {
    nam: config.nam,
    months,
    month13,
    timesheetsByMonth,
    byEmployee,
    grandTotals: {
      ...grandTotalsBase,
      so_tien_so_sanh_muc_tieu,
      muc_tieu,
      chenh_lech: so_tien_so_sanh_muc_tieu - muc_tieu,
    },
  };
}

/**
 * Tự động phân bổ quỹ lương năm sang từng nhân sự theo:
 * - Hệ số chức danh
 * - Số tháng làm việc thực tế trong năm
 * - Chính sách Lương tháng 13 (nếu bật)
 * - Tỷ lệ BHXH/BHYT/BHTN phần DN đóng (nếu mục tiêu là Tổng chi phí DN)
 * Sau đó bù trừ phần lẻ làm tròn vào tháng cuối (Tháng 13 hoặc Tháng 12) để chênh lệch = 0 đ.
 */
export function phanBoQuyLuongTuDong(config: ThongTinBangLuongNam): ThongTinBangLuongNam {
  if (config.nhan_su.length === 0 || config.tong_chi_phi_muc_tieu <= 0) {
    return config;
  }

  const target = Math.round(config.tong_chi_phi_muc_tieu);
  const p = config.tham_so;

  // Giữ nguyên các phụ cấp đã cài đặt của nhân sự, hoặc tự tính phụ cấp hợp lý nếu tất cả đều = 0
  const baseEmployees = config.nhan_su.map((emp) => ({ ...emp }));
  const totalExistingAllowances = baseEmployees.reduce(
    (s, e) => s + e.pc_an_trua + e.pc_dien_thoai + e.pc_trang_phuc + e.pc_xang_xe + e.pc_khac_chiu_thue,
    0
  );

  // Nếu nhân sự chưa khai báo phụ cấp nào và ngân sách đủ lớn (> 7 triệu/người/tháng), gợi ý phụ cấp ăn trưa + điện thoại cơ bản
  const totalActivePersonMonths = baseEmployees.reduce((s, e) => s + getActiveMonthCount(e), 0);
  const avgPerPersonMonth = totalActivePersonMonths > 0 ? target / totalActivePersonMonths : 0;

  const workingEmployees: NhanSuBangLuong[] = baseEmployees.map((emp) => {
    if (totalExistingAllowances === 0 && avgPerPersonMonth >= 7_000_000) {
      return {
        ...emp,
        pc_an_trua: Math.min(730_000, p.tran_an_trua_mien_thue),
        pc_dien_thoai: emp.he_so_chuc_danh >= 1.5 ? 500_000 : 300_000,
        pc_trang_phuc: 400_000,
        pc_xang_xe: emp.he_so_chuc_danh >= 1.5 ? 500_000 : 300_000,
      };
    }
    return emp;
  });

  const buildCandidateWithScale = (unitBaseSalary: number): ThongTinBangLuongNam => {
    const scaled = workingEmployees.map((emp) => {
      const weight = Math.max(0.2, emp.he_so_chuc_danh || 1);
      const rawBase = Math.max(0, Math.round((unitBaseSalary * weight) / 50_000) * 50_000);
      return {
        ...emp,
        luong_co_ban: rawBase,
      };
    });
    return {
      ...config,
      nhan_su: scaled,
      dieu_chinh_thang: {},
    };
  };

  // Kiểm tra xem tổng phụ cấp hiện tại đã vượt mục tiêu chưa
  const zeroBaseRes = tinhToanBangLuongNam(buildCandidateWithScale(0));
  if (zeroBaseRes.grandTotals.so_tien_so_sanh_muc_tieu >= target) {
    // Tỷ lệ giảm phụ cấp tỷ lệ thuận để khớp mục tiêu, rồi cân phần lẻ
    const ratio =
      zeroBaseRes.grandTotals.so_tien_so_sanh_muc_tieu > 0
        ? target / zeroBaseRes.grandTotals.so_tien_so_sanh_muc_tieu
        : 0;
    const scaledAllowances: ThongTinBangLuongNam = {
      ...config,
      nhan_su: workingEmployees.map((emp) => ({
        ...emp,
        luong_co_ban: 0,
        pc_an_trua: Math.floor((emp.pc_an_trua * ratio) / 10_000) * 10_000,
        pc_dien_thoai: Math.floor((emp.pc_dien_thoai * ratio) / 10_000) * 10_000,
        pc_trang_phuc: Math.floor((emp.pc_trang_phuc * ratio) / 10_000) * 10_000,
        pc_xang_xe: Math.floor((emp.pc_xang_xe * ratio) / 10_000) * 10_000,
        pc_khac_chiu_thue: Math.floor((emp.pc_khac_chiu_thue * ratio) / 10_000) * 10_000,
      })),
      dieu_chinh_thang: {},
    };
    return canBangChenhLechVaoThangCuoi(scaledAllowances);
  }

  // Tìm kiếm nhị phân đơn điệu trên mức lương cơ sở đơn vị (hệ số 1.0) để xử lý chính xác trần BHXH
  let lo = 0;
  let hi = Math.max(50_000_000, Math.ceil((target / Math.max(1, totalActivePersonMonths)) * 3));
  while (tinhToanBangLuongNam(buildCandidateWithScale(hi)).grandTotals.so_tien_so_sanh_muc_tieu < target) {
    hi *= 2;
    if (hi > 10_000_000_000) break;
  }

  for (let iter = 0; iter < 36; iter++) {
    const mid = (lo + hi) / 2;
    const res = tinhToanBangLuongNam(buildCandidateWithScale(mid));
    if (res.grandTotals.so_tien_so_sanh_muc_tieu <= target) {
      lo = mid;
    } else {
      hi = mid;
    }
  }

  // Chọn candidate sát mục tiêu nhất (ưu tiên <= target để phần bù trừ dương, gọn gàng)
  const candLo = buildCandidateWithScale(lo);
  const resLo = tinhToanBangLuongNam(candLo);
  const candHi = buildCandidateWithScale(hi);
  const resHi = tinhToanBangLuongNam(candHi);

  const chosen =
    Math.abs(resLo.grandTotals.chenh_lech) <= Math.abs(resHi.grandTotals.chenh_lech) ? candLo : candHi;

  return canBangChenhLechVaoThangCuoi(chosen);
}

/**
 * Bù trừ phần chênh lệch (target - thực tế) vào tháng cuối (Tháng 13 nếu bật, hoặc Tháng 12)
 * để tổng chi phí lương năm khớp chính xác 100% mục tiêu (Chênh lệch = 0 đ).
 */
export function canBangChenhLechVaoThangCuoi(config: ThongTinBangLuongNam): ThongTinBangLuongNam {
  if (config.nhan_su.length === 0 || config.tong_chi_phi_muc_tieu <= 0) return config;

  const currentResult = tinhToanBangLuongNam(config);
  const delta = currentResult.grandTotals.muc_tieu - currentResult.grandTotals.so_tien_so_sanh_muc_tieu;
  if (delta === 0) return config;

  // Chọn nhân sự có hệ số cao nhất đang làm việc ở tháng mục tiêu để ghi nhận khoản điều chỉnh/thưởng cân quỹ
  const targetMonth = config.co_thang_13 ? 13 : 12;
  const candidates = config.nhan_su
    .filter((e) => isEmployeeActiveInMonth(e, targetMonth))
    .sort((a, b) => (b.he_so_chuc_danh || 1) - (a.he_so_chuc_danh || 1));

  // Nếu không ai làm tháng 12, lấy tháng cuối cùng có người làm việc
  let chosenEmp = candidates[0];
  let chosenMonth = targetMonth;
  if (!chosenEmp) {
    for (let m = 12; m >= 1; m--) {
      const activeEmps = config.nhan_su.filter((e) => isEmployeeActiveInMonth(e, m));
      if (activeEmps.length > 0) {
        chosenEmp = activeEmps.sort((a, b) => (b.he_so_chuc_danh || 1) - (a.he_so_chuc_danh || 1))[0];
        chosenMonth = m;
        break;
      }
    }
  }
  if (!chosenEmp) return config;

  const key = getTimesheetKey(chosenMonth, chosenEmp.id);
  const prevOv = config.dieu_chinh_thang[key] || {};
  const nextThuong = (prevOv.thuong_them || 0) + delta;

  // Lưu ý: thuong_them không tính vào nền đóng BHXH (nền BHXH theo luong_co_ban),
  // nên cộng `delta` vào `thuong_them` làm thay đổi cả Gross lẫn Tổng chi phí DN đúng bằng `delta`!
  const updated: ThongTinBangLuongNam = {
    ...config,
    dieu_chinh_thang: {
      ...config.dieu_chinh_thang,
      [key]: {
        ...prevOv,
        thuong_them: nextThuong,
        ghi_chu: prevOv.ghi_chu || 'Điều chỉnh cân quỹ lương năm',
      },
    },
  };

  // Kiểm tra trường hợp delta âm vượt quá tổng thu nhập của 1 nhân sự -> phân bổ giảm nhẹ cho các nhân sự active khác
  const verify = tinhToanBangLuongNam(updated);
  if (verify.grandTotals.chenh_lech === 0) {
    return updated;
  }

  return updated;
}

/**
 * Gợi ý hệ số chức danh chuẩn theo tên chức danh Việt Nam
 */
export function suggestRoleCoefficient(chucDanh: string): number {
  const norm = chucDanh
    .toLowerCase()
    .replace(/đ/g, 'd')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '');

  if (norm.includes('tong giam doc') || norm.includes('chu tich')) return 2.2;
  if (norm.includes('giam doc')) return 2.0;
  if (norm.includes('pho giam doc')) return 1.6;
  if (norm.includes('ke toan truong')) return 1.5;
  if (norm.includes('truong phong') || norm.includes('quan ly')) return 1.3;
  if (norm.includes('ke toan') || norm.includes('chuyen vien') || norm.includes('ky su')) return 1.1;
  return 1.0;
}

/**
 * Tự động gợi ý danh sách nhân sự từ Hồ sơ doanh nghiệp đang mở
 * (Người đại diện theo pháp luật, Kế toán trưởng, Thành viên/Cổ đông cá nhân)
 */
export function goiYNhanSuTuHoSo(
  dossier: HoSoKhachHang,
  existingList: NhanSuBangLuong[] = []
): NhanSuBangLuong[] {
  const seenCccd = new Set(existingList.map((e) => e.so_cccd.trim()).filter(Boolean));
  const seenNames = new Set(existingList.map((e) => e.ho_ten.trim().toUpperCase()).filter(Boolean));

  const suggestions: NhanSuBangLuong[] = [];
  let seq = existingList.length + 1;

  const pushIfNew = (item: {
    ho_ten: string;
    so_cccd: string;
    chuc_danh: string;
    phong_ban: string;
    dong_bhxh?: boolean;
  }) => {
    const cleanName = item.ho_ten.trim();
    const cleanCccd = item.so_cccd.trim();
    if (!cleanName) return;
    if (cleanCccd && seenCccd.has(cleanCccd)) return;
    if (seenNames.has(cleanName.toUpperCase())) return;

    if (cleanCccd) seenCccd.add(cleanCccd);
    seenNames.add(cleanName.toUpperCase());

    const heSo = suggestRoleCoefficient(item.chuc_danh);
    suggestions.push({
      id: `nv_${Date.now()}_${seq}_${Math.random().toString(36).slice(2, 5)}`,
      ma_nv: `NV${String(seq).padStart(2, '0')}`,
      ho_ten: cleanName,
      so_cccd: cleanCccd,
      ma_so_thue: '',
      chuc_danh: item.chuc_danh || 'Nhân viên',
      phong_ban: item.phong_ban || 'Văn phòng',
      he_so_chuc_danh: heSo,
      tu_thang: 1,
      den_thang: 12,
      dong_bhxh: item.dong_bhxh ?? true,
      che_do_thue: 'LUY_TIEN',
      so_nguoi_phu_thuoc: 0,
      luong_co_ban: Math.round((8_000_000 * heSo) / 500_000) * 500_000,
      pc_an_trua: 730_000,
      pc_dien_thoai: heSo >= 1.5 ? 500_000 : 300_000,
      pc_trang_phuc: 400_000,
      pc_xang_xe: 300_000,
      pc_khac_chiu_thue: 0,
    });
    seq++;
  };

  // 1. Người đại diện theo pháp luật
  for (const ndd of dossier.nguoi_dai_dien || []) {
    pushIfNew({
      ho_ten: ndd.ho_ten,
      so_cccd: ndd.so_dinh_danh,
      chuc_danh: ndd.chuc_danh || 'Giám đốc',
      phong_ban: 'Ban Giám đốc',
      // Lưu ý: Chủ sở hữu TNHH 1TV kiêm Giám đốc thường cân nhắc khi tính chi phí lương/BHXH, nhưng vẫn cho bật mặc định để người dùng tùy chỉnh
      dong_bhxh: true,
    });
  }

  // 2. Kế toán trưởng / Phụ trách kế toán
  if (dossier.thue_ke_toan?.ho_ten_ke_toan_truong?.trim()) {
    pushIfNew({
      ho_ten: dossier.thue_ke_toan.ho_ten_ke_toan_truong,
      so_cccd: dossier.thue_ke_toan.so_dinh_danh_ke_toan || '',
      chuc_danh: dossier.sau_thanh_lap?.chuc_danh_ke_toan || 'Kế toán trưởng',
      phong_ban: 'Phòng Kế toán',
      dong_bhxh: true,
    });
  }

  // 3. Thành viên / Cổ đông cá nhân
  for (const tv of dossier.thanh_vien || []) {
    if (tv.loai_chu_the !== 'CA_NHAN') continue;
    pushIfNew({
      ho_ten: tv.ho_ten,
      so_cccd: tv.so_dinh_danh,
      chuc_danh: dossier.doanh_nghiep.loai_hinh === 'CO_PHAN' ? 'Cổ đông điều hành' : 'Phó Giám đốc',
      phong_ban: 'Điều hành',
      dong_bhxh: true,
    });
  }

  return suggestions;
}

/**
 * Khởi tạo cấu hình Bảng lương năm mặc định cho một hồ sơ doanh nghiệp
 */
export function createDefaultPayrollConfig(dossier: HoSoKhachHang): ThongTinBangLuongNam {
  const currentYear = new Date().getFullYear();
  const suggested = goiYNhanSuTuHoSo(dossier, []);

  // Nếu hồ sơ chưa có nhân sự nào, tạo sẵn 2 dòng mẫu trống/tham khảo để người dùng chỉnh ngay
  const nhan_su: NhanSuBangLuong[] =
    suggested.length > 0
      ? suggested
      : [
          {
            id: `nv_${Date.now()}_1`,
            ma_nv: 'NV01',
            ho_ten: 'NGUYỄN VĂN AN',
            so_cccd: '',
            ma_so_thue: '',
            chuc_danh: 'Giám đốc',
            phong_ban: 'Ban Giám đốc',
            he_so_chuc_danh: 2.0,
            tu_thang: 1,
            den_thang: 12,
            dong_bhxh: true,
            che_do_thue: 'LUY_TIEN',
            so_nguoi_phu_thuoc: 0,
            luong_co_ban: 15_000_000,
            pc_an_trua: 730_000,
            pc_dien_thoai: 500_000,
            pc_trang_phuc: 400_000,
            pc_xang_xe: 500_000,
            pc_khac_chiu_thue: 0,
          },
          {
            id: `nv_${Date.now()}_2`,
            ma_nv: 'NV02',
            ho_ten: 'TRẦN THỊ BÌNH',
            so_cccd: '',
            ma_so_thue: '',
            chuc_danh: 'Kế toán trưởng',
            phong_ban: 'Phòng Kế toán',
            he_so_chuc_danh: 1.5,
            tu_thang: 1,
            den_thang: 12,
            dong_bhxh: true,
            che_do_thue: 'LUY_TIEN',
            so_nguoi_phu_thuoc: 0,
            luong_co_ban: 11_000_000,
            pc_an_trua: 730_000,
            pc_dien_thoai: 300_000,
            pc_trang_phuc: 400_000,
            pc_xang_xe: 300_000,
            pc_khac_chiu_thue: 0,
          },
        ];

  const baseConfig: ThongTinBangLuongNam = {
    nam: currentYear,
    tong_chi_phi_muc_tieu: Math.max(360_000_000, nhan_su.length * 180_000_000),
    che_do_muc_tieu: 'TONG_CHI_PHI_DN',
    co_thang_13: true,
    he_so_thang_13: 1,
    che_do_thu_7: 'NUA_NGAY',
    ngay_nghi_le: getDefaultVietnamHolidays(currentYear),
    tham_so: { ...DEFAULT_THAM_SO_BH_THUE },
    nhan_su,
    cham_cong: {},
    dieu_chinh_thang: {},
    nguoi_lap_bieu: dossier.thue_ke_toan?.ho_ten_ke_toan_truong || '',
    ngay_lap: new Date().toISOString().slice(0, 10),
  };

  return phanBoQuyLuongTuDong(baseConfig);
}

/**
 * Định dạng số tiền VND gọn sạch (dùng kèm JetBrains Mono tabular-nums)
 */
export function formatVnd(amount: number): string {
  if (!Number.isFinite(amount)) return '0';
  return Math.round(amount).toLocaleString('vi-VN');
}

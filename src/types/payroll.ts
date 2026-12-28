/**
 * Cấu trúc dữ liệu phân hệ Bảng Chấm Công & Bảng Lương Năm
 * Gắn trực tiếp vào từng hồ sơ doanh nghiệp (HoSoKhachHang.bang_luong)
 */

export type CheDoMucTieuQuyLuong = 'TONG_CHI_PHI_DN' | 'TONG_GROSS';

export type CheDoThu7 = 'NGHI' | 'NUA_NGAY' | 'CA_NGAY';

export type CheDoThueTNCN = 'LUY_TIEN' | 'KHAU_TRU_10' | 'KHONG_KHAU_TRU';

/**
 * Ký hiệu chấm công từng ngày:
 * - X: Làm việc cả ngày (1.0 công)
 * - N: Làm việc nửa ngày (0.5 công — hiển thị "X/2")
 * - L: Nghỉ lễ, Tết hưởng nguyên lương (1.0 công)
 * - P: Nghỉ phép năm hưởng lương (1.0 công)
 * - KL: Nghỉ không lương (0 công)
 * - CN: Chủ nhật nghỉ (0 công)
 * - T7: Thứ 7 nghỉ (0 công)
 * - '': Ngoài thời gian làm việc
 */
export type KyHieuChamCong = 'X' | 'N' | 'L' | 'P' | 'KL' | 'CN' | 'T7' | '';

export interface ThamSoBaoHiemThue {
  /** Tỷ lệ đóng của Người lao động (%) */
  bhxh_nld: number;
  bhyt_nld: number;
  bhtn_nld: number;
  /** Tỷ lệ đóng của Doanh nghiệp (%) */
  bhxh_dn: number;
  bhyt_dn: number;
  bhtn_dn: number;
  /** Mức trần lương đóng BHXH & BHYT (20 × Lương cơ sở) */
  tran_dong_bhxh_bhyt: number;
  /** Mức trần lương đóng BHTN (20 × Lương tối thiểu vùng) */
  tran_dong_bhtn: number;
  /** Mức lương tối thiểu vùng tham chiếu */
  luong_toi_thieu_vung: number;
  /** Giảm trừ gia cảnh bản thân (đ/tháng) */
  giam_tru_ban_than: number;
  /** Giảm trừ người phụ thuộc (đ/người/tháng) */
  giam_tru_nguoi_phu_thuoc: number;
  /** Mức trần phụ cấp ăn trưa miễn thuế TNCN (đ/tháng) */
  tran_an_trua_mien_thue: number;
  /** Mức trần phụ cấp trang phục bằng tiền miễn thuế TNCN (đ/tháng — mặc định 5.000.000/12) */
  tran_trang_phuc_mien_thue_thang: number;
}

export interface NhanSuBangLuong {
  id: string;
  ma_nv: string;
  ho_ten: string;
  so_cccd: string;
  ma_so_thue: string;
  chuc_danh: string;
  phong_ban: string;
  /** Hệ số dùng để phân bổ quỹ lương năm theo chức danh (VD: 2.0, 1.5, 1.0, 0.8) */
  he_so_chuc_danh: number;
  /** Làm việc từ tháng (1..12) */
  tu_thang: number;
  /** Làm việc đến tháng (1..12) */
  den_thang: number;
  /** Bật/tắt đóng BHXH, BHYT, BHTN cho từng nhân sự */
  dong_bhxh: boolean;
  /** Chế độ tính thuế TNCN cho từng nhân sự */
  che_do_thue: CheDoThueTNCN;
  /** Số người phụ thuộc đăng ký giảm trừ */
  so_nguoi_phu_thuoc: number;
  /** Mức lương cơ bản / lương đóng BHXH theo hợp đồng (đ/tháng) */
  luong_co_ban: number;
  /** Phụ cấp ăn trưa (đ/tháng) */
  pc_an_trua: number;
  /** Phụ cấp điện thoại (đ/tháng) */
  pc_dien_thoai: number;
  /** Phụ cấp trang phục (đ/tháng) */
  pc_trang_phuc: number;
  /** Phụ cấp xăng xe / đi lại (đ/tháng) */
  pc_xang_xe: number;
  /** Phụ cấp khác chịu thuế (trách nhiệm, chức vụ, hiệu suất...) (đ/tháng) */
  pc_khac_chiu_thue: number;
}

/** Ghi đè thủ công cho một nhân sự trong một tháng cụ thể (tháng 1..12 hoặc 13) */
export interface DieuChinhLuongThang {
  luong_co_ban?: number;
  pc_an_trua?: number;
  pc_dien_thoai?: number;
  pc_trang_phuc?: number;
  pc_xang_xe?: number;
  pc_khac_chiu_thue?: number;
  /** Thưởng / điều chỉnh bổ sung trong tháng (cũng dùng cho Tháng 13 hoặc cân quỹ) */
  thuong_them?: number;
  ghi_chu?: string;
}

export interface ThongTinBangLuongNam {
  nam: number;
  tong_chi_phi_muc_tieu: number;
  che_do_muc_tieu: CheDoMucTieuQuyLuong;
  co_thang_13: boolean;
  /** Hệ số lương tháng 13 (mặc định 1.0 = 1 tháng lương cơ bản) */
  he_so_thang_13: number;
  che_do_thu_7: CheDoThu7;
  /** Danh sách ngày nghỉ lễ/Tết trong năm dạng MM-DD (VD: "01-01", "04-30") */
  ngay_nghi_le: string[];
  tham_so: ThamSoBaoHiemThue;
  nhan_su: NhanSuBangLuong[];
  /**
   * Dữ liệu chấm công nén gọn theo key `${month}_${empId}`.
   * Giá trị là chuỗi mã ngày phân tách bằng dấu phẩy (VD: "X,X,X,X,X,N,CN,...").
   */
  cham_cong: Record<string, string>;
  /**
   * Các ô lương chỉnh tay theo key `${month}_${empId}` (month: 1..12 hoặc 13).
   */
  dieu_chinh_thang: Record<string, DieuChinhLuongThang>;
  nguoi_lap_bieu: string;
  ngay_lap: string;
}

/** Kết quả tổng hợp chấm công của một nhân sự trong một tháng */
export interface TongHopChamCongNhanSu {
  empId: string;
  active: boolean;
  codes: KyHieuChamCong[];
  cong_chuan: number;
  cong_di_lam: number;
  cong_le: number;
  cong_phep: number;
  nghi_khong_luong: number;
  tong_cong_huong_luong: number;
}

/** Kết quả tính lương chi tiết của một nhân sự trong một tháng (1..12 hoặc 13) */
export interface DongLuongNhanSuThang {
  emp: NhanSuBangLuong;
  month: number;
  active: boolean;
  hasOverride: boolean;
  cong_chuan: number;
  tong_cong_huong_luong: number;
  luong_co_ban: number;
  luong_theo_cong: number;
  pc_an_trua: number;
  pc_dien_thoai: number;
  pc_trang_phuc: number;
  pc_xang_xe: number;
  pc_khac_chiu_thue: number;
  thuong_them: number;
  tong_phu_cap: number;
  phu_cap_mien_thue: number;
  tong_thu_nhap: number;
  luong_dong_bhxh: number;
  bhxh_nld: number;
  bhyt_nld: number;
  bhtn_nld: number;
  tong_bh_nld: number;
  bhxh_dn: number;
  bhyt_dn: number;
  bhtn_dn: number;
  tong_bh_dn: number;
  thu_nhap_chiu_thue: number;
  giam_tru_gia_canh: number;
  thu_nhap_tinh_thue: number;
  thue_tncn: number;
  thuc_linh: number;
  tong_chi_phi_dn: number;
  ghi_chu: string;
}

export interface TongHopBangLuongThang {
  month: number;
  label: string;
  cong_chuan: number;
  rows: DongLuongNhanSuThang[];
  totals: {
    luong_co_ban: number;
    luong_theo_cong: number;
    tong_phu_cap: number;
    phu_cap_mien_thue: number;
    thuong_them: number;
    tong_thu_nhap: number;
    bhxh_nld: number;
    bhyt_nld: number;
    bhtn_nld: number;
    tong_bh_nld: number;
    bhxh_dn: number;
    bhyt_dn: number;
    bhtn_dn: number;
    tong_bh_dn: number;
    thu_nhap_tinh_thue: number;
    thue_tncn: number;
    thuc_linh: number;
    tong_chi_phi_dn: number;
  };
}

export interface TongHopNamNhanSu {
  emp: NhanSuBangLuong;
  so_thang_lam_viec: number;
  tong_cong_nam: number;
  tong_thu_nhap: number;
  luong_thang_13: number;
  tong_bh_nld: number;
  tong_bh_dn: number;
  tong_thue_tncn: number;
  tong_thuc_linh: number;
  tong_chi_phi_dn: number;
}

export interface KetQuaTinhBangLuongNam {
  nam: number;
  months: TongHopBangLuongThang[]; // Tháng 1..12
  month13: TongHopBangLuongThang | null; // Tháng 13 nếu bật
  timesheetsByMonth: Record<number, Record<string, TongHopChamCongNhanSu>>;
  byEmployee: TongHopNamNhanSu[];
  grandTotals: {
    tong_thu_nhap: number;
    tong_bh_nld: number;
    tong_bh_dn: number;
    tong_thue_tncn: number;
    tong_thuc_linh: number;
    tong_chi_phi_dn: number;
    so_tien_so_sanh_muc_tieu: number;
    muc_tieu: number;
    chenh_lech: number;
  };
}

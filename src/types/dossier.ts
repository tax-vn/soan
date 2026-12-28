/**
 * Cấu trúc dữ liệu cốt lõi cho ứng dụng Soạn Hồ Sơ Đăng Ký Doanh Nghiệp Việt Nam
 * Toàn bộ dữ liệu được lưu cục bộ trên trình duyệt (IndexedDB), không gửi ra ngoài.
 */

export type LoaiHinhDoanhNghiep =
  | 'DNTN'       // Doanh nghiệp tư nhân
  | 'TNHH_1TV'   // Công ty TNHH một thành viên
  | 'TNHH_2TV'   // Công ty TNHH hai thành viên trở lên
  | 'CO_PHAN'    // Công ty cổ phần
  | 'HOP_DANH';  // Công ty hợp danh

export type TheLoaiHoSo =
  | 'SO_TAI_CHINH'      // 1. Hồ sơ Sở Tài chính
  | 'BAO_HIEM_XA_HOI'   // 2. Hồ sơ Bảo hiểm xã hội
  | 'CO_QUAN_THUE';     // 3. Hồ sơ Cơ quan Thuế

export type LoaiHoSo =
  // 1. Hồ sơ Sở Tài chính
  | 'THANH_LAP_MOI'
  | 'THAY_DOI_NOI_DUNG'
  | 'GIAI_THE'
  | 'TAM_NGUNG'
  | 'HOAT_DONG_TRO_LAI'
  | 'CAP_LAI_GP'
  | 'SAU_THANH_LAP'
  | 'STC_KHAC'
  // 2. Hồ sơ Bảo hiểm xã hội
  | 'BHXH_TK3_DON_VI'
  | 'BHXH_HD_LAO_DONG'
  | 'BHXH_HD_GIAO_KHOAN'
  | 'BHXH_TANG_GIAM'
  | 'BHXH_KHAC'
  // 3. Hồ sơ Cơ quan Thuế
  | 'THUE_BO_NHIEM_KE_TOAN'
  | 'THUE_BO_NHIEM_GIAM_DOC'
  | 'THUE_HD_THUE_MUON'
  | 'THUE_CHAM_DUT_MST'
  | 'THUE_HAI_QUAN'
  | 'THUE_KHAC';

export type NhomBieuMau =
  | 'GIAY_DE_NGHI'
  | 'DIEU_LE'
  | 'DANH_SACH_TV_CD'
  | 'CHU_SO_HUU_HUONG_LOI'
  | 'GIAY_UY_QUYEN'
  | 'BIEN_BAN_HOP'
  | 'QUYET_DINH'
  | 'HOP_DONG'
  | 'CONG_VAN_THONG_BAO'
  | 'TO_KHAI_BHXH'
  | 'SO_NOI_BO'
  | 'KHAC';

export const SUPER_ADMIN_EMAIL = 'thongbao.khaithue@gmail.com';

/** Nhóm (a): Thông tin chung doanh nghiệp */
export interface ThongTinDoanhNghiep {
  loai_hinh: LoaiHinhDoanhNghiep;
  loai_ho_so: LoaiHoSo;
  ma_so_doanh_nghiep: string; // Dùng cho hồ sơ thay đổi
  ten_cong_ty: string;        // Tên tiếng Việt đầy đủ (VD: CÔNG TY TNHH THƯƠNG MẠI AN PHÁT)
  ten_nuoc_ngoai: string;     // Tên bằng tiếng nước ngoài
  ten_viet_tat: string;       // Tên viết tắt (dùng để đặt tên file xuất tự động)
  so_nha_duong: string;       // Số nhà, ngách, hẻm, ngõ, đường/phố/thôn/xóm
  xa_phuong: string;          // Xã / Phường / Đặc khu (theo đơn vị hành chính hiện hành)
  tinh_thanh_pho: string;     // Tỉnh / Thành phố trực thuộc Trung ương
  dien_thoai: string;
  email: string;
  website: string;
  co_quan_tiep_nhan: string;  // VD: Phòng Đăng ký kinh doanh - Sở Tài chính Thành phố Hà Nội
  ngay_ky: string;            // ISO yyyy-mm-dd
  noi_ky: string;             // VD: Hà Nội
}

/** Nhóm (b): Ngành nghề kinh doanh (VSIC cấp 4) */
export interface NganhNgheItem {
  id: string;
  ma_nganh: string;
  ten_nganh: string;
  chi_tiet: string;
  la_nganh_chinh: boolean;
}

/** Nhóm (c): Vốn điều lệ & góp vốn */
export interface ThongTinVon {
  von_dieu_le: number;
  menh_gia_co_phan: number;       // Dùng cho Công ty Cổ phần (mặc định 10.000 đ)
  tong_so_co_phan: number;
  phuong_thuc_gop_von: string;    // VD: Tiền mặt hoặc chuyển khoản (Đồng Việt Nam)
  thoi_han_gop_von: string;       // VD: Trong thời hạn 90 ngày kể từ ngày được cấp GCN ĐKDN
  nguon_von_ngan_sach: number;
  nguon_von_tu_nhan: number;
  nguon_von_nuoc_ngoai: number;
}

/** Nhóm (d): Thành viên / Cổ đông sáng lập / Chủ sở hữu */
export interface ThanhVienItem {
  id: string;
  loai_chu_the: 'CA_NHAN' | 'TO_CHUC';
  ho_ten: string;                  // Họ tên cá nhân hoặc Tên tổ chức
  ngay_sinh: string;               // yyyy-mm-dd (cá nhân)
  gioi_tinh: 'Nam' | 'Nữ' | '';
  dan_toc: string;
  quoc_tich: string;
  so_dinh_danh: string;            // 12 chữ số CCCD/Định danh cá nhân hoặc Mã số DN (nếu là tổ chức)
  ngay_cap_giay_to: string;
  noi_cap_giay_to: string;
  dia_chi_thuong_tru: string;
  dia_chi_lien_lac: string;
  // Thông tin bổ sung nếu là tổ chức
  nguoi_dai_dien_uy_quyen: string;
  so_dinh_danh_ndd_uq: string;
  chuc_vu_ndd_uq: string;
  // Thông tin góp vốn
  so_von_gop: number;
  so_co_phan: number;
  loai_co_phan: string;            // VD: Cổ phần phổ thông
  ty_le_gop_von: number;           // %
  loai_tai_san_gop: string;        // VD: Đồng Việt Nam
  thoi_han_gop: string;
  ghi_chu: string;
  // Thông tin góp vốn / thanh toán cổ phần thực tế (bộ hồ sơ nội bộ sau thành lập)
  so_von_thuc_gop?: number;
  so_co_phan_thuc_tt?: number;
  hinh_thuc_gop?: string;          // VD: Chuyển khoản
  chung_tu_gop_von?: string;       // Số, ngày giấy báo có / ủy nhiệm chi
  ngay_hoan_thanh_gop?: string;    // ISO yyyy-mm-dd
  so_gcn_von_gop?: string;         // Số GCN phần vốn góp / Số cổ phiếu
}

/** Nhóm (e): Người đại diện theo pháp luật */
export interface NguoiDaiDienItem {
  id: string;
  lien_ket_thanh_vien_id?: string; // Nếu chọn từ danh sách thành viên
  ho_ten: string;
  chuc_danh: string;               // Giám đốc, Tổng giám đốc, Chủ tịch HĐTV, Chủ tịch HĐQT...
  gioi_tinh: 'Nam' | 'Nữ';
  ngay_sinh: string;
  dan_toc: string;
  quoc_tich: string;
  so_dinh_danh: string;
  dia_chi_thuong_tru: string;
  dia_chi_lien_lac: string;
  dien_thoai: string;
  email: string;
}

/** Nhóm (f): Chủ sở hữu hưởng lợi (theo Luật DN sửa đổi 2025 / Thông tư 68/2025/TT-BTC) */
export interface ChuSoHuuHuongLoiItem {
  id: string;
  ho_ten: string;
  ngay_sinh: string;
  gioi_tinh: 'Nam' | 'Nữ';
  quoc_tich: string;
  dan_toc: string;
  so_dinh_danh: string;
  ngay_cap_giay_to?: string;       // Ngày cấp Giấy tờ pháp lý (Cột 5 Mẫu 68)
  noi_cap_giay_to?: string;        // Cơ quan cấp Giấy tờ pháp lý (Cột 5 Mẫu 68)
  dia_chi_lien_lac: string;
  ty_le_so_huu_truc_tiep: number;
  ty_le_so_huu_gian_tiep: number;
  quyen_chi_phoi: string;          // VD: Sở hữu trực tiếp từ 25% vốn điều lệ trở lên
  nhom_quan_he?: string;           // Nhóm cá nhân có quan hệ gia đình/hợp đồng (Cột 16)
  kiem_soat_doanh_nghiep?: string; // Tiêu chí kiểm soát doanh nghiệp (Cột 17)
  nguoi_quan_ly_dn?: string;       // Người quản lý doanh nghiệp (Cột 18)
}

/** Nhóm (g): Thông tin thuế, bảo hiểm xã hội, kế toán */
export interface ThongTinThueKeToan {
  hinh_thuc_hach_toan: 'Hạch toán độc lập' | 'Hạch toán phụ thuộc';
  phuong_phap_tinh_thue_gtgt:
    | 'Khấu trừ'
    | 'Trực tiếp trên GTGT'
    | 'Trực tiếp trên doanh số'
    | 'Không phải nộp thuế GTGT';
  nam_tai_chinh_tu: string;        // VD: 01/01
  nam_tai_chinh_den: string;       // VD: 31/12
  tong_so_lao_dong_du_kien: number;
  phuong_thuc_dong_bhxh: 'Hàng tháng' | '3 tháng một lần' | '6 tháng một lần';
  su_dung_hoa_don_dien_tu: boolean;
  ho_ten_ke_toan_truong: string;
  dien_thoai_ke_toan: string;
  so_dinh_danh_ke_toan: string;
  dia_chi_nhan_thong_bao_thue: string;
}

/** Nhóm (h): Người nộp hồ sơ / Người được ủy quyền */
export interface ThongTinNguoiNop {
  la_nguoi_duoc_uy_quyen: boolean;
  ho_ten: string;
  ngay_sinh: string;
  gioi_tinh: 'Nam' | 'Nữ';
  so_dinh_danh: string;
  ngay_cap: string;
  noi_cap: string;
  dia_chi_lien_lac: string;
  dien_thoai: string;
  email: string;
  pham_vi_uy_quyen: string;
  thoi_han_uy_quyen: string;
}

/** Nhóm (i): Thông tin bộ hồ sơ nội bộ sau khi thành lập (TNHH 2TV & Công ty Cổ phần) */
export interface ThongTinSauThanhLap {
  // Thông tin chung sau khi được cấp GCN ĐKDN
  ngay_cap_gcn_dkdn: string;       // ISO yyyy-mm-dd
  han_gop_von_ngay: string;        // ISO yyyy-mm-dd (mặc định +90 ngày kể từ ngày cấp GCN)
  ngan_hang_mo_tk: string;         // Ngân hàng mở tài khoản công ty
  che_do_ke_toan: string;          // VD: Thông tư 99/2025/TT-BTC hoặc Chế độ kế toán doanh nghiệp nhỏ và vừa
  chuc_danh_ke_toan: 'Kế toán trưởng' | 'Người phụ trách kế toán';
  trinh_do_ke_toan: string;        // VD: Cử nhân Kế toán
  ngay_bo_nhiem_gd: string;        // ISO yyyy-mm-dd
  ngay_bo_nhiem_kt: string;        // ISO yyyy-mm-dd
  nguoi_lap_so: string;            // Người lập Sổ ĐKTV / ĐKCĐ / Sổ CSH hưởng lợi
  ngay_cap_nhat_csh: string;       // ISO yyyy-mm-dd

  // Số hiệu văn bản
  so_bb_hop: string;               // VD: 01/2026/BB-HĐTV hoặc 01/2026/BB-ĐHĐCĐ
  so_nghi_quyet: string;           // VD: 01/2026/NQ-HĐTV hoặc 01/2026/NQ-ĐHĐCĐ
  so_bb_hdqt: string;              // VD: 01/2026/BB-HĐQT (CTCP)
  so_nq_hdqt: string;              // VD: 01/2026/NQ-HĐQT (CTCP)
  so_qd_bo_nhiem_gd: string;       // VD: 01/2026/QĐ-HĐTV hoặc 01/2026/QĐ-HĐQT
  so_qd_bo_nhiem_kt: string;       // VD: 02/2026/QĐ-GĐ

  // Diễn biến cuộc họp chính (HĐTV lần 1 / ĐHĐCĐ lần 1)
  gio_bat_dau: string;
  phut_bat_dau: string;
  gio_ket_thuc: string;
  phut_ket_thuc: string;
  chu_toa_hop: string;
  thu_ky_hop: string;
  chu_tich_hoi_dong: string;       // Chủ tịch HĐTV (TNHH 2TV) / Chủ tịch HĐQT (CTCP)
  nhiem_ky_nam: string;            // VD: 05
  nhiem_ky_tu_nam: string;         // VD: 2026
  nhiem_ky_den_nam: string;        // VD: 2031
  ty_le_tan_thanh: string;         // VD: 100
  ty_le_khong_tan_thanh: string;   // VD: 0
  ty_le_y_kien_khac: string;       // VD: 0
  y_kien_khac: string;

  // Nội dung riêng cho Công ty Cổ phần (ĐHĐCĐ & HĐQT)
  ban_kiem_phieu: string;
  danh_sach_hdqt: string[];        // Danh sách họ tên thành viên HĐQT (3–11 người)
  co_ban_kiem_soat: boolean;
  nhiem_ky_bks_nam: string;
  danh_sach_bks: string;
  thu_lao_hdqt_bks: string;
  gio_bat_dau_hdqt: string;
  phut_bat_dau_hdqt: string;
  gio_ket_thuc_hdqt: string;
  phut_ket_thuc_hdqt: string;
  chu_toa_hdqt: string;
  thu_ky_hdqt: string;
  thoi_han_bo_nhiem_gd: string;    // Số năm, VD: 05
  muc_luong_gd: string;
  co_phan_uu_dai: number;
}

/** Hồ sơ một khách hàng hoàn chỉnh */
export interface HoSoKhachHang {
  id: string;
  ten_hien_thi: string;            // Tên ngắn trong danh sách hồ sơ
  ghi_chu_noi_bo: string;
  ngay_tao: string;
  ngay_cap_nhat: string;
  doanh_nghiep: ThongTinDoanhNghiep;
  nganh_nghe: NganhNgheItem[];
  von: ThongTinVon;
  thanh_vien: ThanhVienItem[];
  nguoi_dai_dien: NguoiDaiDienItem[];
  chu_so_huu_huong_loi: ChuSoHuuHuongLoiItem[];
  thue_ke_toan: ThongTinThueKeToan;
  nguoi_nop: ThongTinNguoiNop;
  sau_thanh_lap?: ThongTinSauThanhLap;
  /** Phân hệ Bảng chấm công & Bảng lương năm gắn với hồ sơ doanh nghiệp */
  bang_luong?: import('./payroll').ThongTinBangLuongNam;
  /** Các trường bổ sung phát hiện tự động từ file Word mẫu riêng của người dùng */
  truong_bo_sung: Record<string, string>;
}

/** Metadata & nội dung nhị phân của một File Word Mẫu (.docx) */
export interface BieuMauWord {
  id: string;
  ten_bieu_mau: string;            // VD: Giấy đề nghị đăng ký doanh nghiệp (TNHH 2TV)
  the_loai?: TheLoaiHoSo;          // 1 trong 3 thể loại: Sở Tài chính / BHXH / Cơ quan Thuế
  nhom: NhomBieuMau;
  hau_to_file: string;             // VD: GiayDeNghi → {{ten_viet_tat}}_GiayDeNghi.docx
  ap_dung_loai_hinh: LoaiHinhDoanhNghiep[]; // Mảng rỗng = áp dụng mọi loại hình
  ap_dung_nghiep_vu?: LoaiHoSo[];           // Mảng rỗng / undefined = dùng chung cho thể loại
  can_cu_phap_ly: string;          // VD: Thông tư 68/2025/TT-BTC / Quyết định BHXH
  phien_ban: string;               // VD: v1.0
  ngay_ap_dung: string;            // yyyy-mm-dd
  trang_thai: 'HIEU_LUC' | 'HET_HIEU_LUC';
  la_mau_mac_dinh: boolean;
  nguon_luu?: 'CLOUD' | 'LOCAL';
  uploaded_by_email?: string;
  chunk_count?: number;
  ten_file_goc: string;
  kich_thuoc_bytes: number;
  ngay_tai_len: string;
  /** Các tag phát hiện tự động từ XML file Word */
  truong_phat_hien: string[];
  vong_lap_phat_hien: string[];
  /** Nội dung nhị phân file .docx lưu cục bộ / tải từ Cloud */
  file_data: ArrayBuffer;
}

/** Phân quyền tài khoản con do Super Admin (thongbao.khaithue@gmail.com) cấp */
export interface SubAccountPermission {
  id: string;
  email: string;
  displayName: string;
  role: 'SUB_USER' | 'MANAGER';
  status: 'ACTIVE' | 'SUSPENDED';
  allowedCategories: TheLoaiHoSo[];
  allowAllInCategories: boolean;
  allowedTemplateIds: string[];
  notes: string;
  createdBy: string;
  createdAt?: string;
  updatedAt?: string;
}

export interface KetQuaKiemTra {
  muc_do: 'LOI' | 'CANH_BAO';
  nhom_tab: string;
  noi_dung: string;
}

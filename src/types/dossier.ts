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

export type LoaiHoSo =
  | 'THANH_LAP_MOI'
  | 'THAY_DOI_NOI_DUNG'
  | 'TAM_NGUNG'
  | 'GIAI_THE'
  | 'THUE_HAI_QUAN';

export type NhomBieuMau =
  | 'GIAY_DE_NGHI'
  | 'DIEU_LE'
  | 'DANH_SACH_TV_CD'
  | 'CHU_SO_HUU_HUONG_LOI'
  | 'GIAY_UY_QUYEN'
  | 'BIEN_BAN_HOP'
  | 'QUYET_DINH'
  | 'KHAC';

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

/** Nhóm (f): Chủ sở hữu hưởng lợi (theo Luật DN sửa đổi 2025 / NĐ hướng dẫn) */
export interface ChuSoHuuHuongLoiItem {
  id: string;
  ho_ten: string;
  ngay_sinh: string;
  gioi_tinh: 'Nam' | 'Nữ';
  quoc_tich: string;
  dan_toc: string;
  so_dinh_danh: string;
  dia_chi_lien_lac: string;
  ty_le_so_huu_truc_tiep: number;
  ty_le_so_huu_gian_tiep: number;
  quyen_chi_phoi: string;          // VD: Sở hữu trực tiếp từ 25% vốn điều lệ trở lên
}

/** Nhóm (g): Thông tin thuế, bảo hiểm xã hội, kế toán */
export interface ThongTinThueKeToan {
  hinh_thuc_hach_toan: 'Hạch toán độc lập' | 'Hạch toán phụ thuộc';
  phuong_phap_tinh_thue_gtgt: 'Khấu trừ' | 'Trực tiếp trên GTGT' | 'Trực tiếp trên doanh số';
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
  /** Các trường bổ sung phát hiện tự động từ file Word mẫu riêng của người dùng */
  truong_bo_sung: Record<string, string>;
}

/** Metadata & nội dung nhị phân của một File Word Mẫu (.docx) */
export interface BieuMauWord {
  id: string;
  ten_bieu_mau: string;            // VD: Giấy đề nghị đăng ký doanh nghiệp (TNHH 2TV)
  nhom: NhomBieuMau;
  hau_to_file: string;             // VD: GiayDeNghi → {{ten_viet_tat}}_GiayDeNghi.docx
  ap_dung_loai_hinh: LoaiHinhDoanhNghiep[]; // Mảng rỗng = áp dụng mọi loại hình
  ap_dung_nghiep_vu?: LoaiHoSo[];           // Mảng rỗng / undefined = dùng chung cho mọi nghiệp vụ
  can_cu_phap_ly: string;          // VD: Thông tư 68/2025/TT-BTC / Thông tư 01/2021/TT-BKHĐT
  phien_ban: string;               // VD: v2.0
  ngay_ap_dung: string;            // yyyy-mm-dd
  trang_thai: 'HIEU_LUC' | 'HET_HIEU_LUC';
  la_mau_mac_dinh: boolean;
  ten_file_goc: string;
  kich_thuoc_bytes: number;
  ngay_tai_len: string;
  /** Các tag phát hiện tự động từ XML file Word */
  truong_phat_hien: string[];
  vong_lap_phat_hien: string[];
  /** Nội dung nhị phân file .docx lưu cục bộ trong IndexedDB */
  file_data: ArrayBuffer;
}

export interface KetQuaKiemTra {
  muc_do: 'LOI' | 'CANH_BAO';
  nhom_tab: string;
  noi_dung: string;
}

/**
 * Danh mục toàn văn 495 mã ngành kinh tế Việt Nam cấp 4 theo Phụ lục I
 * Quyết định 36/2025/QĐ-TTg (ban hành 29/09/2025, hiệu lực từ 15/11/2025 — thay thế Quyết định 27/2018/QĐ-TTg)
 * và danh sách Tỉnh/Thành phố trực thuộc Trung ương sau sắp xếp đơn vị hành chính 2025.
 * Người dùng cũng có thể nạp/cập nhật danh mục riêng từ file Excel (.xlsx/.csv) ngay trong tab Ngành nghề.
 */

import { DANH_MUC_VSIC_QD36, type VsicCatalogItem } from './vsicQd36';

export type { VsicCatalogItem };

/** Toàn văn 495 mã ngành cấp 4 chính thức theo Phụ lục I Quyết định 36/2025/QĐ-TTg */
export const DANH_MUC_VSIC: VsicCatalogItem[] = DANH_MUC_VSIC_QD36;

/**
 * Các mã ngành phổ biến thuộc Quyết định 27/2018/QĐ-TTg cũ đã bị bãi bỏ hoặc đổi mã
 * theo Quyết định 36/2025/QĐ-TTg (hiệu lực từ 15/11/2025) để hệ thống tự động cảnh báo khi soạn hồ sơ.
 */
export const MA_NGANH_BAI_BO_QD36: Record<string, string> = {
  '4511':
    'Mã 4511 (QĐ 27/2018) đã đổi theo QĐ 36/2025/QĐ-TTg — vui lòng chọn mã bán buôn/bán lẻ ô tô mới (nhóm 467 hoặc 4781).',
  '4512':
    'Mã 4512 (QĐ 27/2018) đã đổi theo QĐ 36/2025/QĐ-TTg — vui lòng chọn mã 4781 (Bán lẻ ô tô và xe có động cơ khác).',
  '4513':
    'Mã 4513 (QĐ 27/2018) đã đổi theo QĐ 36/2025/QĐ-TTg — vui lòng chọn mã 4610 hoặc 4790 (trung gian bán lẻ).',
  '4520':
    'Mã 4520 (QĐ 27/2018) đã đổi theo QĐ 36/2025/QĐ-TTg — vui lòng chọn mã 9531 (Sửa chữa, bảo dưỡng ô tô và xe có động cơ khác).',
  '4530':
    'Mã 4530 (QĐ 27/2018) đã đổi theo QĐ 36/2025/QĐ-TTg — vui lòng chọn mã 4782 (Bán lẻ phụ tùng ô tô) hoặc nhóm 467.',
  '4541':
    'Mã 4541 (QĐ 27/2018) đã đổi theo QĐ 36/2025/QĐ-TTg — vui lòng chọn mã 4783 (Bán lẻ mô tô, xe máy và phụ tùng).',
  '4542':
    'Mã 4542 (QĐ 27/2018) đã đổi theo QĐ 36/2025/QĐ-TTg — vui lòng chọn mã 9532 (Sửa chữa, bảo dưỡng mô tô, xe máy).',
  '4543':
    'Mã 4543 (QĐ 27/2018) đã đổi theo QĐ 36/2025/QĐ-TTg — vui lòng chọn mã 4783 (Bán lẻ mô tô, xe máy, phụ tùng).',
  '4741':
    'Mã 4741 (QĐ 27/2018) đã gộp theo QĐ 36/2025/QĐ-TTg — vui lòng chọn mã 4740 (Bán lẻ thiết bị công nghệ thông tin và truyền thông).',
  '4742':
    'Mã 4742 (QĐ 27/2018) đã gộp theo QĐ 36/2025/QĐ-TTg — vui lòng chọn mã 4740 (Bán lẻ thiết bị công nghệ thông tin và truyền thông).',
  '4789':
    'Mã 4789 (bán lẻ tại chợ/lưu động theo QĐ 27/2018) đã bãi bỏ theo QĐ 36/2025/QĐ-TTg — hãy chọn mã bán lẻ tương ứng theo nhóm hàng hóa trong ngành 47.',
  '4791':
    'Mã 4791 (bán lẻ qua bưu điện/internet theo QĐ 27/2018) đã bãi bỏ theo QĐ 36/2025/QĐ-TTg — hãy chọn mã bán lẻ tương ứng theo nhóm hàng hóa thuộc ngành 47.',
  '4799':
    'Mã 4799 (QĐ 27/2018) đã bãi bỏ theo QĐ 36/2025/QĐ-TTg — hãy chọn mã bán lẻ theo nhóm hàng hóa hoặc 4790 (Hoạt động dịch vụ trung gian bán lẻ).',
  '6201':
    'Mã 6201 (Lập trình máy vi tính theo QĐ 27/2018) đã tách theo QĐ 36/2025/QĐ-TTg — hãy chọn mã 6219 (Lập trình máy tính khác) hoặc 6211 (Phát triển trò chơi điện tử).',
  '6202':
    'Mã 6202 (QĐ 27/2018) đã đổi theo QĐ 36/2025/QĐ-TTg — hãy chọn mã 6220 (Tư vấn máy tính và quản lý cơ sở hạ tầng máy tính).',
  '6209':
    'Mã 6209 (QĐ 27/2018) đã đổi theo QĐ 36/2025/QĐ-TTg — hãy chọn mã 6290 (Hoạt động dịch vụ máy tính và công nghệ thông tin khác).',
  '6311':
    'Mã 6311 (QĐ 27/2018) đã đổi theo QĐ 36/2025/QĐ-TTg — hãy chọn mã 6310 (Cơ sở hạ tầng công nghệ thông tin, xử lý dữ liệu, lưu trữ và các hoạt động liên quan).',
  '6312':
    'Mã 6312 (Cổng thông tin theo QĐ 27/2018) đã đổi theo QĐ 36/2025/QĐ-TTg — hãy chọn mã 6390 (Hoạt động cổng tìm kiếm web và các dịch vụ thông tin khác).',
  '6399':
    'Mã 6399 (QĐ 27/2018) đã đổi theo QĐ 36/2025/QĐ-TTg — hãy chọn mã 6390 (Hoạt động cổng tìm kiếm web và các dịch vụ thông tin khác).',
  '6820':
    'Mã 6820 (QĐ 27/2018) đã tách theo QĐ 36/2025/QĐ-TTg — hãy chọn mã 6821 (Dịch vụ trung gian cho hoạt động bất động sản) hoặc 6829 (Hoạt động bất động sản khác trên cơ sở phí hoặc hợp đồng).',
};

/** Danh sách 34 Tỉnh/Thành phố trực thuộc Trung ương (đơn vị hành chính 2 cấp hiện hành từ 01/07/2025) */
export const TINH_THANH_PHO_VN: string[] = [
  'Thành phố Hà Nội',
  'Thành phố Hồ Chí Minh',
  'Thành phố Hải Phòng',
  'Thành phố Đà Nẵng',
  'Thành phố Cần Thơ',
  'Thành phố Huế',
  'Tỉnh An Giang',
  'Tỉnh Bắc Ninh',
  'Tỉnh Cà Mau',
  'Tỉnh Cao Bằng',
  'Tỉnh Đắk Lắk',
  'Tỉnh Điện Biên',
  'Tỉnh Đồng Nai',
  'Tỉnh Đồng Tháp',
  'Tỉnh Gia Lai',
  'Tỉnh Hà Tĩnh',
  'Tỉnh Hưng Yên',
  'Tỉnh Khánh Hòa',
  'Tỉnh Lai Châu',
  'Tỉnh Lâm Đồng',
  'Tỉnh Lạng Sơn',
  'Tỉnh Lào Cai',
  'Tỉnh Nghệ An',
  'Tỉnh Ninh Bình',
  'Tỉnh Phú Thọ',
  'Tỉnh Quảng Ngãi',
  'Tỉnh Quảng Ninh',
  'Tỉnh Quảng Trị',
  'Tỉnh Sơn La',
  'Tỉnh Tây Ninh',
  'Tỉnh Thái Nguyên',
  'Tỉnh Thanh Hóa',
  'Tỉnh Tuyên Quang',
  'Tỉnh Vĩnh Long',
];

/**
 * Danh sách trường chuẩn thống nhất dùng chung cho mọi file Word mẫu
 * (Dùng để hiển thị trong Tài liệu hướng dẫn gắn {{truong}} và để phân biệt trường chuẩn vs trường bổ sung)
 */
export interface TruongChuanInfo {
  nhom: string;
  tag: string;
  mo_ta: string;
  vi_du: string;
}

export const DANH_SACH_TRUONG_CHUAN: TruongChuanInfo[] = [
  // Doanh nghiệp
  { nhom: 'Thông tin doanh nghiệp', tag: '{{ten_cong_ty}}', mo_ta: 'Tên công ty tiếng Việt', vi_du: 'CÔNG TY TNHH CÔNG NGHỆ AN PHÁT' },
  { nhom: 'Thông tin doanh nghiệp', tag: '{{ten_cong_ty|upper}}', mo_ta: 'Tên công ty viết IN HOA', vi_du: 'CÔNG TY TNHH CÔNG NGHỆ AN PHÁT' },
  { nhom: 'Thông tin doanh nghiệp', tag: '{{ten_nuoc_ngoai}}', mo_ta: 'Tên bằng tiếng nước ngoài', vi_du: 'AN PHAT TECHNOLOGY COMPANY LIMITED' },
  { nhom: 'Thông tin doanh nghiệp', tag: '{{ten_viet_tat}}', mo_ta: 'Tên viết tắt của doanh nghiệp', vi_du: 'AN PHAT TECH CO., LTD' },
  { nhom: 'Thông tin doanh nghiệp', tag: '{{loai_hinh_ten}}', mo_ta: 'Tên đầy đủ loại hình doanh nghiệp', vi_du: 'Công ty TNHH hai thành viên trở lên' },
  { nhom: 'Thông tin doanh nghiệp', tag: '{{ma_so_doanh_nghiep}}', mo_ta: 'Mã số doanh nghiệp (hồ sơ thay đổi)', vi_du: '0109876543' },
  { nhom: 'Thông tin doanh nghiệp', tag: '{{dia_chi_tru_so}}', mo_ta: 'Địa chỉ trụ sở đầy đủ ghép sẵn', vi_du: 'Số 18 Lý Thường Kiệt, Phường Cửa Nam, Thành phố Hà Nội, Việt Nam' },
  { nhom: 'Thông tin doanh nghiệp', tag: '{{so_nha_duong}}', mo_ta: 'Số nhà, đường/phố', vi_du: 'Số 18 Lý Thường Kiệt' },
  { nhom: 'Thông tin doanh nghiệp', tag: '{{xa_phuong}}', mo_ta: 'Xã / Phường / Đặc khu', vi_du: 'Phường Cửa Nam' },
  { nhom: 'Thông tin doanh nghiệp', tag: '{{tinh_thanh_pho}}', mo_ta: 'Tỉnh / Thành phố', vi_du: 'Thành phố Hà Nội' },
  { nhom: 'Thông tin doanh nghiệp', tag: '{{dien_thoai}}', mo_ta: 'Số điện thoại trụ sở', vi_du: '0912345678' },
  { nhom: 'Thông tin doanh nghiệp', tag: '{{email}}', mo_ta: 'Email doanh nghiệp', vi_du: 'lienhe@anphat.vn' },
  { nhom: 'Thông tin doanh nghiệp', tag: '{{website}}', mo_ta: 'Website doanh nghiệp', vi_du: 'https://anphat.vn' },
  { nhom: 'Thông tin doanh nghiệp', tag: '{{co_quan_tiep_nhan}}', mo_ta: 'Cơ quan ĐKKD tiếp nhận hồ sơ', vi_du: 'Phòng Đăng ký kinh doanh - Sở Tài chính Thành phố Hà Nội' },
  { nhom: 'Thông tin doanh nghiệp', tag: '{{noi_ky}}', mo_ta: 'Địa danh nơi ký hồ sơ', vi_du: 'Hà Nội' },
  { nhom: 'Thông tin doanh nghiệp', tag: '{{ngay_ky|date}}', mo_ta: 'Ngày ký dạng "ngày ... tháng ... năm ..."', vi_du: 'ngày 15 tháng 03 năm 2026' },
  { nhom: 'Thông tin doanh nghiệp', tag: '{{ngay_ky|date_short}}', mo_ta: 'Ngày ký dạng dd/mm/yyyy', vi_du: '15/03/2026' },

  // Vốn điều lệ
  { nhom: 'Vốn điều lệ', tag: '{{von_dieu_le|number}}', mo_ta: 'Vốn điều lệ dạng số có dấu chấm', vi_du: '2.000.000.000' },
  { nhom: 'Vốn điều lệ', tag: '{{von_dieu_le_chu}}', mo_ta: 'Vốn điều lệ tự đọc thành chữ tiếng Việt', vi_du: 'Hai tỷ đồng' },
  { nhom: 'Vốn điều lệ', tag: '{{von_dieu_le|money_words}}', mo_ta: 'Bộ lọc đọc số bất kỳ thành chữ VNĐ', vi_du: 'Hai tỷ đồng' },
  { nhom: 'Vốn điều lệ', tag: '{{menh_gia_co_phan|number}}', mo_ta: 'Mệnh giá cổ phần (CTCP)', vi_du: '10.000' },
  { nhom: 'Vốn điều lệ', tag: '{{tong_so_co_phan|number}}', mo_ta: 'Tổng số cổ phần (CTCP)', vi_du: '200.000' },
  { nhom: 'Vốn điều lệ', tag: '{{phuong_thuc_gop_von}}', mo_ta: 'Phương thức góp vốn', vi_du: 'Tiền mặt hoặc chuyển khoản (Đồng Việt Nam)' },
  { nhom: 'Vốn điều lệ', tag: '{{thoi_han_gop_von}}', mo_ta: 'Thời hạn góp đủ vốn', vi_du: 'Trong thời hạn 90 ngày kể từ ngày được cấp GCN ĐKDN' },

  // Người đại diện theo pháp luật (chính)
  { nhom: 'Người đại diện theo pháp luật', tag: '{{ndd_ho_ten}}', mo_ta: 'Họ tên NĐDPL đầu tiên', vi_du: 'Nguyễn Văn An' },
  { nhom: 'Người đại diện theo pháp luật', tag: '{{ndd_ho_ten|upper}}', mo_ta: 'Họ tên NĐDPL viết IN HOA (vị trí ký tên)', vi_du: 'NGUYỄN VĂN AN' },
  { nhom: 'Người đại diện theo pháp luật', tag: '{{ndd_chuc_danh}}', mo_ta: 'Chức danh NĐDPL', vi_du: 'Giám đốc' },
  { nhom: 'Người đại diện theo pháp luật', tag: '{{ndd_so_dinh_danh}}', mo_ta: 'Số định danh cá nhân (12 số)', vi_du: '001090012345' },
  { nhom: 'Người đại diện theo pháp luật', tag: '{{ndd_ngay_sinh}}', mo_ta: 'Ngày sinh NĐDPL (dd/mm/yyyy)', vi_du: '12/05/1990' },
  { nhom: 'Người đại diện theo pháp luật', tag: '{{ndd_gioi_tinh}}', mo_ta: 'Giới tính NĐDPL', vi_du: 'Nam' },
  { nhom: 'Người đại diện theo pháp luật', tag: '{{ndd_dia_chi_lien_lac}}', mo_ta: 'Địa chỉ liên lạc NĐDPL', vi_du: 'Phường Giảng Võ, Thành phố Hà Nội' },

  // Thuế, BHXH, Kế toán & Người nộp
  { nhom: 'Thuế, BHXH & Kế toán', tag: '{{hinh_thuc_hach_toan}}', mo_ta: 'Hình thức hạch toán', vi_du: 'Hạch toán độc lập' },
  { nhom: 'Thuế, BHXH & Kế toán', tag: '{{phuong_phap_tinh_thue_gtgt}}', mo_ta: 'Phương pháp tính thuế GTGT', vi_du: 'Khấu trừ' },
  { nhom: 'Thuế, BHXH & Kế toán', tag: '{{tong_so_lao_dong_du_kien}}', mo_ta: 'Tổng số lao động dự kiến', vi_du: '10' },
  { nhom: 'Thuế, BHXH & Kế toán', tag: '{{phuong_thuc_dong_bhxh}}', mo_ta: 'Phương thức đóng BHXH', vi_du: 'Hàng tháng' },
  { nhom: 'Thuế, BHXH & Kế toán', tag: '{{ho_ten_ke_toan_truong}}', mo_ta: 'Họ tên kế toán trưởng / phụ trách kế toán', vi_du: 'Trần Thị Minh' },
  { nhom: 'Người nộp / Ủy quyền', tag: '{{nguoi_nop_ho_ten}}', mo_ta: 'Họ tên người nộp / người được ủy quyền', vi_du: 'Lê Hoàng Nam' },
  { nhom: 'Người nộp / Ủy quyền', tag: '{{nguoi_nop_ho_ten|upper}}', mo_ta: 'Họ tên người nộp viết IN HOA', vi_du: 'LÊ HOÀNG NAM' },
  { nhom: 'Người nộp / Ủy quyền', tag: '{{nguoi_nop_so_dinh_danh}}', mo_ta: 'Số định danh người được ủy quyền', vi_du: '034095009876' },
  { nhom: 'Người nộp / Ủy quyền', tag: '{{nguoi_nop_dien_thoai}}', mo_ta: 'Điện thoại người nộp hồ sơ', vi_du: '0988112233' },
  { nhom: 'Người nộp / Ủy quyền', tag: '{{pham_vi_uy_quyen}}', mo_ta: 'Nội dung công việc được ủy quyền', vi_du: 'Nộp hồ sơ, nhận kết quả ĐKDN tại Phòng ĐKKD' },

  // Vòng lặp bảng
  { nhom: 'Danh sách lặp (bảng)', tag: '{#nganh_nghe} ... {/nganh_nghe}', mo_ta: 'Lặp dòng ngành nghề: {{stt}}, {{ma_nganh}}, {{ten_nganh}}, {{chi_tiet}}, {{dau_nganh_chinh}}', vi_du: '1 | 6201 | Lập trình máy vi tính | X' },
  { nhom: 'Danh sách lặp (bảng)', tag: '{#thanh_vien} ... {/thanh_vien}', mo_ta: 'Lặp thành viên/cổ đông: {{stt}}, {{ho_ten}}, {{ho_ten_hoa}}, {{so_dinh_danh}}, {{ngay_sinh}}, {{gioi_tinh}}, {{dia_chi_lien_lac}}, {{so_von_gop|number}}, {{so_co_phan|number}}, {{ty_le_gop_von}}, {{loai_tai_san_gop}}, {{thoi_han_gop}}, {{nguoi_dai_dien_uy_quyen}}', vi_du: 'Dòng bảng danh sách thành viên/cổ đông' },
  { nhom: 'Danh sách lặp (bảng)', tag: '{#nguoi_dai_dien} ... {/nguoi_dai_dien}', mo_ta: 'Lặp danh sách nhiều Người đại diện theo pháp luật', vi_du: 'Dòng danh sách NĐDPL' },
  { nhom: 'Danh sách lặp (bảng)', tag: '{#chu_so_huu_huong_loi} ... {/chu_so_huu_huong_loi}', mo_ta: 'Lặp danh sách Chủ sở hữu hưởng lợi', vi_du: 'Dòng bảng CSH hưởng lợi' },

  // Khối điều kiện theo loại hình
  { nhom: 'Điều kiện theo loại hình', tag: '{#la_dntn} ... {/la_dntn}', mo_ta: 'Chỉ hiển thị khi là Doanh nghiệp tư nhân', vi_du: 'Đoạn văn bản dành riêng cho DNTN' },
  { nhom: 'Điều kiện theo loại hình', tag: '{#la_tnhh_1tv} ... {/la_tnhh_1tv}', mo_ta: 'Chỉ hiển thị khi là TNHH 1 thành viên', vi_du: 'Đoạn quy định Chủ sở hữu công ty' },
  { nhom: 'Điều kiện theo loại hình', tag: '{#la_tnhh_2tv} ... {/la_tnhh_2tv}', mo_ta: 'Chỉ hiển thị khi là TNHH 2 thành viên trở lên', vi_du: 'Đoạn quy định Hội đồng thành viên' },
  { nhom: 'Điều kiện theo loại hình', tag: '{#la_cong_ty_co_phan} ... {/la_cong_ty_co_phan}', mo_ta: 'Chỉ hiển thị khi là Công ty cổ phần', vi_du: 'Đoạn quy định ĐHĐCĐ, HĐQT, cổ phần' },
  { nhom: 'Điều kiện theo loại hình', tag: '{#la_cong_ty_hop_danh} ... {/la_cong_ty_hop_danh}', mo_ta: 'Chỉ hiển thị khi là Công ty hợp danh', vi_du: 'Đoạn quy định Thành viên hợp danh' },

  // Bộ hồ sơ nội bộ sau khi thành lập (TNHH 2TV & Cổ phần)
  { nhom: 'Hồ sơ nội bộ sau thành lập', tag: '{{ngay_cap_gcn_dkdn}}', mo_ta: 'Ngày cấp GCN ĐKDN lần đầu (dd/mm/yyyy)', vi_du: '15/03/2026' },
  { nhom: 'Hồ sơ nội bộ sau thành lập', tag: '{{han_gop_von_ngay}}', mo_ta: 'Hạn chót góp đủ vốn / thanh toán cổ phần 90 ngày (dd/mm/yyyy)', vi_du: '13/06/2026' },
  { nhom: 'Hồ sơ nội bộ sau thành lập', tag: '{{ngan_hang_mo_tk}}', mo_ta: 'Tên ngân hàng mở tài khoản công ty', vi_du: 'Vietcombank - Chi nhánh Hà Nội' },
  { nhom: 'Hồ sơ nội bộ sau thành lập', tag: '{{che_do_ke_toan}}', mo_ta: 'Chế độ kế toán áp dụng', vi_du: 'Thông tư 99/2025/TT-BTC' },
  { nhom: 'Hồ sơ nội bộ sau thành lập', tag: '{{chuc_danh_ke_toan}}', mo_ta: 'Chức danh bổ nhiệm (Kế toán trưởng / Người phụ trách kế toán)', vi_du: 'Người phụ trách kế toán' },
  { nhom: 'Hồ sơ nội bộ sau thành lập', tag: '{{trinh_do_ke_toan}}', mo_ta: 'Trình độ chuyên môn KTT / Người phụ trách kế toán', vi_du: 'Cử nhân Kế toán' },
  { nhom: 'Hồ sơ nội bộ sau thành lập', tag: '{{so_bb_hop}}', mo_ta: 'Số Biên bản họp HĐTV / ĐHĐCĐ lần 1', vi_du: '01/2026/BB-HĐTV' },
  { nhom: 'Hồ sơ nội bộ sau thành lập', tag: '{{so_nghi_quyet}}', mo_ta: 'Số Nghị quyết HĐTV / ĐHĐCĐ', vi_du: '01/2026/NQ-HĐTV' },
  { nhom: 'Hồ sơ nội bộ sau thành lập', tag: '{{so_bb_hdqt}}', mo_ta: 'Số Biên bản họp HĐQT lần 1 (CTCP)', vi_du: '01/2026/BB-HĐQT' },
  { nhom: 'Hồ sơ nội bộ sau thành lập', tag: '{{so_nq_hdqt}}', mo_ta: 'Số Nghị quyết HĐQT (CTCP)', vi_du: '01/2026/NQ-HĐQT' },
  { nhom: 'Hồ sơ nội bộ sau thành lập', tag: '{{so_qd_bo_nhiem_gd}}', mo_ta: 'Số Quyết định bổ nhiệm Giám đốc', vi_du: '01/2026/QĐ-HĐTV' },
  { nhom: 'Hồ sơ nội bộ sau thành lập', tag: '{{so_qd_bo_nhiem_kt}}', mo_ta: 'Số Quyết định bổ nhiệm Kế toán trưởng / Phụ trách KT', vi_du: '02/2026/QĐ-GĐ' },
  { nhom: 'Hồ sơ nội bộ sau thành lập', tag: '{{chu_toa_hop}}', mo_ta: 'Họ tên Chủ tọa cuộc họp HĐTV / ĐHĐCĐ', vi_du: 'Nguyễn Văn An' },
  { nhom: 'Hồ sơ nội bộ sau thành lập', tag: '{{thu_ky_hop}}', mo_ta: 'Họ tên Thư ký cuộc họp', vi_du: 'Trần Thị Minh Châu' },
  { nhom: 'Hồ sơ nội bộ sau thành lập', tag: '{{chu_tich_hoi_dong}}', mo_ta: 'Họ tên Chủ tịch HĐTV / Chủ tịch HĐQT', vi_du: 'Nguyễn Văn An' },
  { nhom: 'Hồ sơ nội bộ sau thành lập', tag: '{{nhiem_ky_nam}}', mo_ta: 'Số năm nhiệm kỳ Chủ tịch HĐTV / HĐQT', vi_du: '05' },
  { nhom: 'Hồ sơ nội bộ sau thành lập', tag: '{{danh_sach_hdqt_text}}', mo_ta: 'Danh sách thành viên HĐQT đánh số tự động (CTCP)', vi_du: '1. Ông/Bà ...; 2. Ông/Bà ...; 3. Ông/Bà ...' },
  { nhom: 'Hồ sơ nội bộ sau thành lập', tag: '{{nguoi_lap_so}}', mo_ta: 'Họ tên người lập Sổ ĐKTV / ĐKCĐ / CSH hưởng lợi', vi_du: 'Phạm Thu Hà' },
];

/** Tập tên khóa gốc chuẩn để phát hiện các trường tùy biến mới trong file Word của người dùng */
export const STANDARD_FIELD_KEYS = new Set<string>([
  'ten_cong_ty',
  'ten_cong_ty_hoa',
  'ten_nuoc_ngoai',
  'ten_viet_tat',
  'loai_hinh',
  'loai_hinh_ten',
  'loai_ho_so',
  'ma_so_doanh_nghiep',
  'dia_chi_tru_so',
  'so_nha_duong',
  'xa_phuong',
  'tinh_thanh_pho',
  'dien_thoai',
  'email',
  'website',
  'co_quan_tiep_nhan',
  'ngay_ky',
  'ngay_ky_chu',
  'ngay_ky_ngan',
  'noi_ky',
  'von_dieu_le',
  'von_dieu_le_chu',
  'menh_gia_co_phan',
  'tong_so_co_phan',
  'phuong_thuc_gop_von',
  'thoi_han_gop_von',
  'nguon_von_ngan_sach',
  'nguon_von_tu_nhan',
  'nguon_von_nuoc_ngoai',
  'nganh_chinh_ma',
  'nganh_chinh_ten',
  'ndd_ho_ten',
  'ndd_ho_ten_hoa',
  'ndd_chuc_danh',
  'ndd_gioi_tinh',
  'ndd_ngay_sinh',
  'ndd_dan_toc',
  'ndd_quoc_tich',
  'ndd_so_dinh_danh',
  'ndd_dia_chi_thuong_tru',
  'ndd_dia_chi_lien_lac',
  'ndd_dien_thoai',
  'ndd_email',
  'chu_so_huu_ho_ten',
  'chu_so_huu_ho_ten_hoa',
  'chu_so_huu_so_dinh_danh',
  'chu_so_huu_dia_chi',
  'hinh_thuc_hach_toan',
  'phuong_phap_tinh_thue_gtgt',
  'nam_tai_chinh_tu',
  'nam_tai_chinh_den',
  'tong_so_lao_dong_du_kien',
  'phuong_thuc_dong_bhxh',
  'su_dung_hoa_don_dien_tu_text',
  'ho_ten_ke_toan_truong',
  'dien_thoai_ke_toan',
  'so_dinh_danh_ke_toan',
  'dia_chi_nhan_thong_bao_thue',
  'nguoi_nop_ho_ten',
  'nguoi_nop_ho_ten_hoa',
  'nguoi_nop_ngay_sinh',
  'nguoi_nop_gioi_tinh',
  'nguoi_nop_so_dinh_danh',
  'nguoi_nop_ngay_cap',
  'nguoi_nop_noi_cap',
  'nguoi_nop_dia_chi_lien_lac',
  'nguoi_nop_dien_thoai',
  'nguoi_nop_email',
  'pham_vi_uy_quyen',
  'thoi_han_uy_quyen',
  // Vòng lặp & biến điều kiện
  'nganh_nghe',
  'thanh_vien',
  'co_dong',
  'nguoi_dai_dien',
  'chu_so_huu_huong_loi',
  'la_dntn',
  'la_tnhh_1tv',
  'la_tnhh_2tv',
  'la_cong_ty_co_phan',
  'la_cong_ty_hop_danh',
  'la_uy_quyen',
  'la_thay_doi',
  'la_thanh_lap_moi',
  // Các trường con trong vòng lặp
  'stt',
  'ma_nganh',
  'ten_nganh',
  'chi_tiet',
  'la_nganh_chinh',
  'dau_nganh_chinh',
  'ho_ten',
  'ho_ten_hoa',
  'loai_chu_the',
  'loai_chu_the_ten',
  'ngay_sinh',
  'gioi_tinh',
  'dan_toc',
  'quoc_tich',
  'so_dinh_danh',
  'ngay_cap_giay_to',
  'noi_cap_giay_to',
  'dia_chi_thuong_tru',
  'dia_chi_lien_lac',
  'nguoi_dai_dien_uy_quyen',
  'so_dinh_danh_ndd_uq',
  'chuc_vu_ndd_uq',
  'so_von_gop',
  'so_co_phan',
  'loai_co_phan',
  'ty_le_gop_von',
  'loai_tai_san_gop',
  'thoi_han_gop',
  'ghi_chu',
  'chuc_danh',
  'ty_le_so_huu_truc_tiep',
  'ty_le_so_huu_gian_tiep',
  'ty_le_so_huu_tong',
  'quyen_chi_phoi',
  // Các trường chuẩn của Bộ hồ sơ nội bộ sau thành lập (TNHH 2TV & CTCP)
  'nam_ky',
  'ngay_cap_gcn_dkdn',
  'han_gop_von_ngay',
  'ngan_hang_mo_tk',
  'che_do_ke_toan',
  'chuc_danh_ke_toan',
  'trinh_do_ke_toan',
  'ngay_bo_nhiem_gd',
  'ngay_bo_nhiem_kt',
  'nguoi_lap_so',
  'nguoi_lap_so_hoa',
  'ngay_cap_nhat_csh',
  'so_bb_hop',
  'so_nghi_quyet',
  'so_bb_hdqt',
  'so_nq_hdqt',
  'so_qd_bo_nhiem_gd',
  'so_qd_bo_nhiem_kt',
  'gio_bat_dau',
  'phut_bat_dau',
  'gio_ket_thuc',
  'phut_ket_thuc',
  'chu_toa_hop',
  'chu_toa_hop_hoa',
  'thu_ky_hop',
  'thu_ky_hop_hoa',
  'chu_tich_hoi_dong',
  'chu_tich_hoi_dong_hoa',
  'nhiem_ky_nam',
  'nhiem_ky_tu_nam',
  'nhiem_ky_den_nam',
  'ty_le_tan_thanh',
  'ty_le_khong_tan_thanh',
  'ty_le_y_kien_khac',
  'y_kien_khac',
  'tong_so_thanh_vien',
  'ban_kiem_phieu',
  'so_tv_hdqt',
  'danh_sach_hdqt_text',
  'thanh_vien_hdqt',
  'co_ban_kiem_soat',
  'so_tv_bks',
  'nhiem_ky_bks_nam',
  'danh_sach_bks',
  'thu_lao_hdqt_bks',
  'gio_bat_dau_hdqt',
  'phut_bat_dau_hdqt',
  'gio_ket_thuc_hdqt',
  'phut_ket_thuc_hdqt',
  'chu_toa_hdqt',
  'chu_toa_hdqt_hoa',
  'thu_ky_hdqt',
  'thu_ky_hdqt_hoa',
  'thoi_han_bo_nhiem_gd',
  'muc_luong_gd',
  'co_phan_uu_dai',
  'tong_so_co_phan_da_ban',
  'tong_von_da_gop',
  'la_sau_thanh_lap',
  // Trường con bổ sung trong vòng lặp thanh_vien / co_dong / thanh_vien_hdqt
  'stt_2so',
  'khong_phai_cuoi',
  'so_von_gop_chu',
  'so_co_phan_chu',
  'so_von_thuc_gop',
  'ty_le_thuc_gop',
  'ty_le_hoan_thanh_gop',
  'trang_thai_gop_von',
  'so_co_phan_thuc_tt',
  'trang_thai_tt_cp',
  'hinh_thuc_gop',
  'chung_tu_gop_von',
  'ngay_hoan_thanh_gop',
  'so_bb_gv_tv',
  'so_bb_ttcp_cd',
  'so_gcn_von_gop',
  'so_co_phieu',
  'ngay_dang_ky_so',
  'so_dinh_danh_ke_toan',
]);

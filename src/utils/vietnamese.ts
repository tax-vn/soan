import { MA_NGANH_BAI_BO_QD36 } from '../data/catalogs';
import type {
  BieuMauWord,
  HoSoKhachHang,
  KetQuaKiemTra,
  LoaiHinhDoanhNghiep,
  LoaiHoSo,
  NhomBieuMau,
  TheLoaiHoSo,
} from '../types/dossier';

export const TEN_LOAI_HINH: Record<LoaiHinhDoanhNghiep, string> = {
  DNTN: 'Doanh nghiệp tư nhân',
  TNHH_1TV: 'Công ty TNHH một thành viên',
  TNHH_2TV: 'Công ty TNHH hai thành viên trở lên',
  CO_PHAN: 'Công ty cổ phần',
  HOP_DANH: 'Công ty hợp danh',
};

export const DANH_SACH_THE_LOAI: TheLoaiHoSo[] = [
  'SO_TAI_CHINH',
  'BAO_HIEM_XA_HOI',
  'CO_QUAN_THUE',
];

export const TEN_THE_LOAI_HO_SO: Record<TheLoaiHoSo, string> = {
  SO_TAI_CHINH: 'Hồ sơ Sở Tài chính',
  BAO_HIEM_XA_HOI: 'Hồ sơ Bảo hiểm xã hội',
  CO_QUAN_THUE: 'Hồ sơ Cơ quan Thuế',
};

export const MO_TA_THE_LOAI_HO_SO: Record<TheLoaiHoSo, string> = {
  SO_TAI_CHINH: 'Đăng ký mới, thay đổi ĐKDN, giải thể, tạm ngừng, hoạt động trở lại, cấp lại giấy phép...',
  BAO_HIEM_XA_HOI: 'Mẫu TK3-TS đăng ký mã đơn vị, hợp đồng lao động, hợp đồng giao khoán, báo tăng/giảm...',
  CO_QUAN_THUE: 'Quyết định bổ nhiệm kế toán, giám đốc, hợp đồng thuê/mượn trụ sở, chấm dứt hiệu lực MST...',
};

export const LOAI_HO_SO_THEO_THE_LOAI: Record<TheLoaiHoSo, LoaiHoSo[]> = {
  SO_TAI_CHINH: [
    'THANH_LAP_MOI',
    'THAY_DOI_NOI_DUNG',
    'GIAI_THE',
    'TAM_NGUNG',
    'HOAT_DONG_TRO_LAI',
    'CAP_LAI_GP',
    'SAU_THANH_LAP',
    'STC_KHAC',
  ],
  BAO_HIEM_XA_HOI: [
    'BHXH_TK3_DON_VI',
    'BHXH_HD_LAO_DONG',
    'BHXH_HD_GIAO_KHOAN',
    'BHXH_TANG_GIAM',
    'BHXH_KHAC',
  ],
  CO_QUAN_THUE: [
    'THUE_BO_NHIEM_KE_TOAN',
    'THUE_BO_NHIEM_GIAM_DOC',
    'THUE_HD_THUE_MUON',
    'THUE_CHAM_DUT_MST',
    'THUE_HAI_QUAN',
    'THUE_KHAC',
  ],
};

export const TEN_LOAI_HO_SO: Record<LoaiHoSo, string> = {
  // 1. Sở Tài chính
  THANH_LAP_MOI: 'Đăng ký thành lập mới',
  THAY_DOI_NOI_DUNG: 'Thay đổi nội dung ĐKDN',
  GIAI_THE: 'Giải thể doanh nghiệp',
  TAM_NGUNG: 'Tạm ngừng kinh doanh',
  HOAT_DONG_TRO_LAI: 'Hoạt động trở lại trước thời hạn',
  CAP_LAI_GP: 'Cấp lại Giấy chứng nhận ĐKDN',
  SAU_THANH_LAP: 'Hồ sơ nội bộ sau thành lập',
  STC_KHAC: 'Hồ sơ Sở Tài chính khác',
  // 2. Bảo hiểm xã hội
  BHXH_TK3_DON_VI: 'Mẫu TK3-TS đăng ký mã đơn vị',
  BHXH_HD_LAO_DONG: 'Hợp đồng lao động',
  BHXH_HD_GIAO_KHOAN: 'Hợp đồng giao khoán / dịch vụ',
  BHXH_TANG_GIAM: 'Báo tăng / giảm / điều chỉnh BHXH',
  BHXH_KHAC: 'Hồ sơ Bảo hiểm xã hội khác',
  // 3. Cơ quan Thuế
  THUE_BO_NHIEM_KE_TOAN: 'Quyết định bổ nhiệm Kế toán trưởng / Phụ trách KT',
  THUE_BO_NHIEM_GIAM_DOC: 'Quyết định bổ nhiệm Giám đốc / Tổng Giám đốc',
  THUE_HD_THUE_MUON: 'Hợp đồng thuê / mượn trụ sở',
  THUE_CHAM_DUT_MST: 'Công văn chấm dứt hiệu lực mã số thuế',
  THUE_HAI_QUAN: 'Khai thuế ban đầu / Thủ tục Thuế - Hải quan',
  THUE_KHAC: 'Hồ sơ Cơ quan Thuế khác',
};

export function getTheLoaiCuaLoaiHoSo(loaiHoSo: LoaiHoSo): TheLoaiHoSo {
  if (LOAI_HO_SO_THEO_THE_LOAI.BAO_HIEM_XA_HOI.includes(loaiHoSo)) return 'BAO_HIEM_XA_HOI';
  if (LOAI_HO_SO_THEO_THE_LOAI.CO_QUAN_THUE.includes(loaiHoSo)) return 'CO_QUAN_THUE';
  return 'SO_TAI_CHINH';
}

export function getTheLoaiCuaBieuMau(tpl: Pick<BieuMauWord, 'the_loai' | 'ap_dung_nghiep_vu'>): TheLoaiHoSo {
  if (
    tpl.the_loai === 'SO_TAI_CHINH' ||
    tpl.the_loai === 'BAO_HIEM_XA_HOI' ||
    tpl.the_loai === 'CO_QUAN_THUE'
  ) {
    return tpl.the_loai;
  }
  const firstNv = tpl.ap_dung_nghiep_vu?.[0];
  if (firstNv) return getTheLoaiCuaLoaiHoSo(firstNv);
  return 'SO_TAI_CHINH';
}

export const TEN_NHOM_BIEU_MAU: Record<NhomBieuMau, string> = {
  GIAY_DE_NGHI: 'Giấy đề nghị / Đơn đăng ký',
  DIEU_LE: 'Điều lệ công ty',
  DANH_SACH_TV_CD: 'Danh sách thành viên / cổ đông',
  CHU_SO_HUU_HUONG_LOI: 'Danh sách chủ sở hữu hưởng lợi',
  GIAY_UY_QUYEN: 'Giấy ủy quyền',
  BIEN_BAN_HOP: 'Biên bản họp / Nghị quyết',
  QUYET_DINH: 'Quyết định bổ nhiệm / thành lập',
  HOP_DONG: 'Hợp đồng (lao động, giao khoán, thuê/mượn)',
  CONG_VAN_THONG_BAO: 'Công văn / Thông báo',
  TO_KHAI_BHXH: 'Tờ khai / Biểu mẫu BHXH (TK3-TS...)',
  SO_NOI_BO: 'Sổ đăng ký & Giấy chứng nhận nội bộ',
  KHAC: 'Biểu mẫu khác',
};

/**
 * Định dạng số nguyên kiểu Việt Nam: 1000000000 -> "1.000.000.000"
 */
export function formatVietnameseNumber(value: number | string | undefined | null): string {
  if (value === undefined || value === null || value === '') return '0';
  const num = typeof value === 'string' ? Number(value.replace(/[^\d.-]/g, '')) : value;
  if (!Number.isFinite(num)) return '0';
  return new Intl.NumberFormat('vi-VN').format(num);
}

/**
 * Định dạng phần trăm chuẩn: 50 -> "50%", 33.33 -> "33,33%"
 */
export function formatVietnamesePercent(value: number | undefined | null): string {
  if (value === undefined || value === null || !Number.isFinite(value)) return '0%';
  const rounded = Math.round(value * 100) / 100;
  return `${rounded.toString().replace('.', ',')}%`;
}

const KHOANG_TRONG_6 = '\u00A0'.repeat(6);

/**
 * Định dạng ngày kiểu hành chính Việt Nam:
 * - "2026-03-15" -> "ngày 15 tháng 03 năm 2026"
 * - "2026" (chỉ giữ năm) -> "ngày      tháng      năm 2026" (đúng 6 khoảng trắng)
 * - "" (bỏ trống) -> "ngày      tháng      năm      " (đúng 6 khoảng trắng mỗi vị trí)
 */
export function formatVietnameseDateLong(isoDate: string | undefined | null): string {
  const raw = (isoDate || '').trim();
  if (!raw) {
    return `ngày${KHOANG_TRONG_6}tháng${KHOANG_TRONG_6}năm${KHOANG_TRONG_6}`;
  }
  if (/^\d{4}$/.test(raw)) {
    return `ngày${KHOANG_TRONG_6}tháng${KHOANG_TRONG_6}năm ${raw}`;
  }
  const match = raw.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (!match) return raw;
  const [, year, month, day] = match;
  return `ngày ${day} tháng ${month} năm ${year}`;
}

/**
 * Định dạng ngày ngắn:
 * - "2026-03-15" -> "15/03/2026"
 * - "2026" -> "      /      /2026" (đúng 6 khoảng trắng)
 * - "" -> ""
 */
export function formatVietnameseDateShort(isoDate: string | undefined | null): string {
  const raw = (isoDate || '').trim();
  if (!raw) return '';
  if (/^\d{4}$/.test(raw)) return `${KHOANG_TRONG_6}/${KHOANG_TRONG_6}/${raw}`;
  const match = raw.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (!match) return raw;
  const [, year, month, day] = match;
  return `${day}/${month}/${year}`;
}

/**
 * Chuyển chuỗi sang IN HOA chuẩn tiếng Việt (đảm bảo giữ đúng dấu Ă, Â, Đ, Ê, Ô, Ơ, Ư)
 */
export function toVietnameseUpper(str: string | undefined | null): string {
  if (!str) return '';
  return str.toLocaleUpperCase('vi-VN');
}

/**
 * Làm sạch tên viết tắt để đặt tên file an toàn (không dấu, không ký tự đặc biệt)
 */
export function sanitizeFilePrefix(str: string | undefined | null): string {
  if (!str || !str.trim()) return 'HoSoDN';
  return str
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/đ/g, 'd')
    .replace(/Đ/g, 'D')
    .replace(/[^a-zA-Z0-9_-]+/g, '_')
    .replace(/^_+|_+$/g, '')
    .slice(0, 40) || 'HoSoDN';
}

const CHU_SO = ['không', 'một', 'hai', 'ba', 'bốn', 'năm', 'sáu', 'bảy', 'tám', 'chín'];
const DON_VI_NHOM = ['', 'nghìn', 'triệu', 'tỷ', 'nghìn tỷ', 'triệu tỷ'];

function docBoBaSo(baSo: number, docDayDuTram: boolean): string {
  const tram = Math.floor(baSo / 100);
  const chuc = Math.floor((baSo % 100) / 10);
  const donVi = baSo % 10;
  const parts: string[] = [];

  if (tram > 0 || docDayDuTram) {
    parts.push(`${CHU_SO[tram]} trăm`);
    if (chuc === 0 && donVi > 0) {
      parts.push('linh');
    }
  }

  if (chuc > 1) {
    parts.push(`${CHU_SO[chuc]} mươi`);
    if (donVi === 1) {
      parts.push('mốt');
    } else if (donVi === 4) {
      parts.push('tư');
    } else if (donVi === 5) {
      parts.push('lăm');
    } else if (donVi > 0) {
      parts.push(CHU_SO[donVi]);
    }
  } else if (chuc === 1) {
    parts.push('mười');
    if (donVi === 5) {
      parts.push('lăm');
    } else if (donVi > 0) {
      parts.push(CHU_SO[donVi]);
    }
  } else if (donVi > 0) {
    parts.push(CHU_SO[donVi]);
  }

  return parts.join(' ');
}

/**
 * Đọc số tiền VNĐ thành chữ tiếng Việt chuẩn hành chính
 * VD: 2.000.000.000 -> "Hai tỷ đồng"
 * VD: 1.500.000.000 -> "Một tỷ năm trăm triệu đồng"
 */
export function docSoTienBangChu(soTien: number | string | undefined | null): string {
  const num = typeof soTien === 'string' ? Math.floor(Number(soTien.replace(/[^\d]/g, ''))) : Math.floor(Number(soTien || 0));
  if (!Number.isFinite(num) || num <= 0) return 'Không đồng';

  const nhom: number[] = [];
  let temp = num;
  while (temp > 0) {
    nhom.push(temp % 1000);
    temp = Math.floor(temp / 1000);
  }

  const ketQua: string[] = [];
  for (let i = nhom.length - 1; i >= 0; i--) {
    const giaTri = nhom[i];
    if (giaTri > 0) {
      const docDayDuTram = i < nhom.length - 1;
      const text = docBoBaSo(giaTri, docDayDuTram);
      const donVi = DON_VI_NHOM[i] || '';
      ketQua.push(donVi ? `${text} ${donVi}` : text);
    }
  }

  const sentence = ketQua.join(' ').replace(/\s+/g, ' ').trim();
  if (!sentence) return 'Không đồng';
  return sentence.charAt(0).toLocaleUpperCase('vi-VN') + sentence.slice(1) + ' đồng';
}

/**
 * Đọc số lượng (VD: số lượng cổ phần) thành chữ tiếng Việt không kèm "đồng"
 * VD: 120000 -> "Một trăm hai mươi nghìn cổ phần" (khi truyền đơn vị "cổ phần")
 */
export function docSoLuongBangChu(
  soLuong: number | string | undefined | null,
  donVi = ''
): string {
  const withDong = docSoTienBangChu(soLuong);
  const base = withDong.replace(/\s+đồng$/i, '').trim();
  return donVi ? `${base} ${donVi}` : base;
}

/**
 * Cộng thêm số ngày vào ngày ISO (yyyy-mm-dd), dùng để tự tính hạn góp vốn 90 ngày
 */
export function addDaysIso(isoDate: string | undefined | null, days: number): string {
  const raw = (isoDate || '').trim();
  const match = raw.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (!match) return '';
  const dt = new Date(Date.UTC(Number(match[1]), Number(match[2]) - 1, Number(match[3])));
  dt.setUTCDate(dt.getUTCDate() + days);
  return dt.toISOString().slice(0, 10);
}

/**
 * Kiểm tra định dạng số định danh cá nhân (12 chữ số)
 */
export function isValidCCCD(value: string): boolean {
  return /^\d{12}$/.test(value.trim());
}

/**
 * Kiểm tra định dạng mã số doanh nghiệp (10 hoặc 13 chữ số)
 */
export function isValidMSDNT(value: string): boolean {
  return /^\d{10}(-\d{3})?$/.test(value.trim()) || /^\d{13}$/.test(value.trim());
}

/**
 * Kiểm tra định dạng email
 */
export function isValidEmail(value: string): boolean {
  if (!value.trim()) return true; // Cho phép bỏ trống nếu không bắt buộc
  return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(value.trim());
}

/**
 * Kiểm tra định dạng số điện thoại Việt Nam (10–11 chữ số, bắt đầu bằng 0 hoặc +84)
 */
export function isValidVietnamPhone(value: string): boolean {
  if (!value.trim()) return true;
  const cleaned = value.replace(/[\s.-]/g, '');
  return /^(0|\+84)\d{9,10}$/.test(cleaned);
}

/**
 * Ghép địa chỉ đầy đủ theo đơn vị hành chính hiện hành (số nhà/đường, xã/phường, tỉnh/TP, Việt Nam)
 */
export function ghepDiaChiTruSo(soNha: string, xaPhuong: string, tinhTp: string): string {
  return [soNha, xaPhuong, tinhTp, 'Việt Nam']
    .map((s) => s.trim())
    .filter(Boolean)
    .join(', ');
}

/**
 * Kiểm tra toàn bộ hợp lệ nghiệp vụ đăng ký doanh nghiệp (Mục 5)
 */
export function kiemTraHopLeHoSo(hoso: HoSoKhachHang): KetQuaKiemTra[] {
  const ketQua: KetQuaKiemTra[] = [];
  const dn = hoso.doanh_nghiep;

  // 1. Thông tin doanh nghiệp cơ bản
  if (!dn.ten_cong_ty.trim()) {
    ketQua.push({
      muc_do: 'LOI',
      nhom_tab: 'doanh_nghiep',
      noi_dung: 'Chưa nhập tên doanh nghiệp bằng tiếng Việt.',
    });
  }
  if (!dn.so_nha_duong.trim() || !dn.xa_phuong.trim() || !dn.tinh_thanh_pho.trim()) {
    ketQua.push({
      muc_do: 'LOI',
      nhom_tab: 'doanh_nghiep',
      noi_dung: 'Địa chỉ trụ sở chính chưa đầy đủ (cần Số nhà/đường, Xã/phường và Tỉnh/Thành phố).',
    });
  }
  if (dn.dien_thoai.trim() && !isValidVietnamPhone(dn.dien_thoai)) {
    ketQua.push({
      muc_do: 'LOI',
      nhom_tab: 'doanh_nghiep',
      noi_dung: `Số điện thoại doanh nghiệp "${dn.dien_thoai}" chưa đúng định dạng Việt Nam (10 chữ số).`,
    });
  }
  if (!dn.dien_thoai.trim()) {
    ketQua.push({
      muc_do: 'CANH_BAO',
      nhom_tab: 'doanh_nghiep',
      noi_dung: 'Nên nhập số điện thoại liên hệ của doanh nghiệp (bắt buộc trên Giấy đề nghị ĐKDN).',
    });
  }
  if (dn.email.trim() && !isValidEmail(dn.email)) {
    ketQua.push({
      muc_do: 'LOI',
      nhom_tab: 'doanh_nghiep',
      noi_dung: `Email doanh nghiệp "${dn.email}" không đúng định dạng.`,
    });
  }

  // 2. Ngành nghề kinh doanh
  if (hoso.nganh_nghe.length === 0) {
    ketQua.push({
      muc_do: 'LOI',
      nhom_tab: 'nganh_nghe',
      noi_dung: 'Bắt buộc có ít nhất một ngành, nghề kinh doanh (mã cấp 4).',
    });
  } else {
    const soNganhChinh = hoso.nganh_nghe.filter((n) => n.la_nganh_chinh).length;
    if (soNganhChinh === 0) {
      ketQua.push({
        muc_do: 'LOI',
        nhom_tab: 'nganh_nghe',
        noi_dung: 'Chưa đánh dấu ngành, nghề kinh doanh chính (phải chọn đúng 01 ngành chính).',
      });
    } else if (soNganhChinh > 1) {
      ketQua.push({
        muc_do: 'LOI',
        nhom_tab: 'nganh_nghe',
        noi_dung: `Đang đánh dấu ${soNganhChinh} ngành chính — quy định chỉ được chọn duy nhất 01 ngành chính.`,
      });
    }
    hoso.nganh_nghe.forEach((n, idx) => {
      const code = n.ma_nganh.trim();
      if (!/^\d{4}$/.test(code)) {
        ketQua.push({
          muc_do: 'CANH_BAO',
          nhom_tab: 'nganh_nghe',
          noi_dung: `Ngành dòng ${idx + 1} có mã "${n.ma_nganh}" chưa đúng định dạng mã ngành cấp 4 (4 chữ số).`,
        });
      } else if (MA_NGANH_BAI_BO_QD36[code]) {
        ketQua.push({
          muc_do: 'CANH_BAO',
          nhom_tab: 'nganh_nghe',
          noi_dung: `Ngành dòng ${idx + 1}: ${MA_NGANH_BAI_BO_QD36[code]}`,
        });
      }
    });
  }

  // 3. Vốn điều lệ & đối chiếu góp vốn
  if (!hoso.von.von_dieu_le || hoso.von.von_dieu_le <= 0) {
    ketQua.push({
      muc_do: 'LOI',
      nhom_tab: 'von',
      noi_dung: 'Vốn điều lệ phải lớn hơn 0 đồng.',
    });
  }

  // 4. Số lượng thành viên / cổ đông theo loại hình doanh nghiệp
  const soTV = hoso.thanh_vien.length;
  switch (dn.loai_hinh) {
    case 'DNTN':
      if (soTV !== 1) {
        ketQua.push({
          muc_do: 'LOI',
          nhom_tab: 'thanh_vien',
          noi_dung: `Doanh nghiệp tư nhân phải có đúng 01 chủ doanh nghiệp tư nhân (hiện có ${soTV}).`,
        });
      } else if (hoso.thanh_vien[0].loai_chu_the === 'TO_CHUC') {
        ketQua.push({
          muc_do: 'LOI',
          nhom_tab: 'thanh_vien',
          noi_dung: 'Chủ doanh nghiệp tư nhân phải là cá nhân, không thể là tổ chức.',
        });
      }
      break;
    case 'TNHH_1TV':
      if (soTV !== 1) {
        ketQua.push({
          muc_do: 'LOI',
          nhom_tab: 'thanh_vien',
          noi_dung: `Công ty TNHH một thành viên chỉ có duy nhất 01 chủ sở hữu (hiện đang nhập ${soTV}).`,
        });
      }
      break;
    case 'TNHH_2TV':
      if (soTV < 2 || soTV > 50) {
        ketQua.push({
          muc_do: 'LOI',
          nhom_tab: 'thanh_vien',
          noi_dung: `Công ty TNHH hai thành viên trở lên phải có từ 02 đến 50 thành viên (hiện có ${soTV}).`,
        });
      }
      break;
    case 'CO_PHAN':
      if (soTV < 3) {
        ketQua.push({
          muc_do: 'LOI',
          nhom_tab: 'thanh_vien',
          noi_dung: `Công ty cổ phần cần tối thiểu 03 cổ đông sáng lập (hiện có ${soTV}).`,
        });
      }
      break;
    case 'HOP_DANH':
      if (soTV < 2) {
        ketQua.push({
          muc_do: 'LOI',
          nhom_tab: 'thanh_vien',
          noi_dung: `Công ty hợp danh phải có ít nhất 02 thành viên hợp danh là cá nhân (hiện có ${soTV}).`,
        });
      }
      break;
  }

  // Kiểm tra tổng tỷ lệ = 100% và tổng vốn góp = vốn điều lệ
  if (soTV > 0) {
    const tongVonGop = hoso.thanh_vien.reduce((sum, tv) => sum + (Number(tv.so_von_gop) || 0), 0);
    const tongTyLe = hoso.thanh_vien.reduce((sum, tv) => sum + (Number(tv.ty_le_gop_von) || 0), 0);

    if (Math.abs(tongTyLe - 100) > 0.01) {
      ketQua.push({
        muc_do: 'LOI',
        nhom_tab: 'thanh_vien',
        noi_dung: `Tổng tỷ lệ góp vốn hiện là ${formatVietnamesePercent(tongTyLe)}, yêu cầu phải bằng đúng 100%.`,
      });
    }

    if (hoso.von.von_dieu_le > 0 && Math.abs(tongVonGop - hoso.von.von_dieu_le) > 0) {
      ketQua.push({
        muc_do: 'LOI',
        nhom_tab: 'thanh_vien',
        noi_dung: `Tổng vốn góp của các thành viên (${formatVietnameseNumber(tongVonGop)} đ) không khớp Vốn điều lệ (${formatVietnameseNumber(hoso.von.von_dieu_le)} đ).`,
      });
    }

    // Kiểm tra từng thành viên (CCCD 12 số hoặc MSDN)
    hoso.thanh_vien.forEach((tv, idx) => {
      const label = tv.ho_ten.trim() || `Dòng ${idx + 1}`;
      if (!tv.ho_ten.trim()) {
        ketQua.push({
          muc_do: 'LOI',
          nhom_tab: 'thanh_vien',
          noi_dung: `Thành viên/cổ đông dòng ${idx + 1} chưa nhập họ tên.`,
        });
      }
      if (tv.loai_chu_the === 'CA_NHAN') {
        if (!isValidCCCD(tv.so_dinh_danh)) {
          ketQua.push({
            muc_do: 'LOI',
            nhom_tab: 'thanh_vien',
            noi_dung: `Số định danh cá nhân của "${label}" phải gồm đúng 12 chữ số.`,
          });
        }
      } else {
        if (!isValidMSDNT(tv.so_dinh_danh)) {
          ketQua.push({
            muc_do: 'LOI',
            nhom_tab: 'thanh_vien',
            noi_dung: `Mã số doanh nghiệp của tổ chức "${label}" chưa đúng định dạng (10 hoặc 13 số).`,
          });
        }
        if (!tv.nguoi_dai_dien_uy_quyen.trim()) {
          ketQua.push({
            muc_do: 'LOI',
            nhom_tab: 'thanh_vien',
            noi_dung: `Thành viên tổ chức "${label}" chưa nhập Người đại diện theo ủy quyền.`,
          });
        } else if (tv.so_dinh_danh_ndd_uq.trim() && !isValidCCCD(tv.so_dinh_danh_ndd_uq)) {
          ketQua.push({
            muc_do: 'LOI',
            nhom_tab: 'thanh_vien',
            noi_dung: `Số định danh cá nhân của người đại diện theo ủy quyền tổ chức "${label}" phải gồm đúng 12 chữ số.`,
          });
        }
      }
    });
  }

  // 5. Người đại diện theo pháp luật
  if (hoso.nguoi_dai_dien.length === 0) {
    ketQua.push({
      muc_do: 'LOI',
      nhom_tab: 'nguoi_dai_dien',
      noi_dung: 'Cần có ít nhất 01 Người đại diện theo pháp luật.',
    });
  } else {
    hoso.nguoi_dai_dien.forEach((ndd, idx) => {
      const label = ndd.ho_ten.trim() || `Người đại diện #${idx + 1}`;
      if (!ndd.ho_ten.trim()) {
        ketQua.push({
          muc_do: 'LOI',
          nhom_tab: 'nguoi_dai_dien',
          noi_dung: `Người đại diện #${idx + 1} chưa nhập họ tên.`,
        });
      }
      if (!isValidCCCD(ndd.so_dinh_danh)) {
        ketQua.push({
          muc_do: 'LOI',
          nhom_tab: 'nguoi_dai_dien',
          noi_dung: `Số định danh cá nhân của Người đại diện "${label}" phải gồm đúng 12 chữ số.`,
        });
      }
      if (ndd.dien_thoai.trim() && !isValidVietnamPhone(ndd.dien_thoai)) {
        ketQua.push({
          muc_do: 'CANH_BAO',
          nhom_tab: 'nguoi_dai_dien',
          noi_dung: `Số điện thoại của Người đại diện "${label}" chưa đúng định dạng.`,
        });
      }
      if (ndd.email.trim() && !isValidEmail(ndd.email)) {
        ketQua.push({
          muc_do: 'CANH_BAO',
          nhom_tab: 'nguoi_dai_dien',
          noi_dung: `Email của Người đại diện "${label}" chưa đúng định dạng.`,
        });
      }
    });
  }

  // 6. Chủ sở hữu hưởng lợi
  if (dn.loai_hinh !== 'DNTN' && hoso.chu_so_huu_huong_loi.length === 0) {
    ketQua.push({
      muc_do: 'CANH_BAO',
      nhom_tab: 'chu_so_huu_huong_loi',
      noi_dung: 'Chưa kê khai Danh sách Chủ sở hữu hưởng lợi (có thể đồng bộ nhanh từ danh sách thành viên sở hữu ≥ 25%).',
    });
  } else {
    hoso.chu_so_huu_huong_loi.forEach((csh, idx) => {
      if (csh.so_dinh_danh.trim() && !isValidCCCD(csh.so_dinh_danh)) {
        ketQua.push({
          muc_do: 'LOI',
          nhom_tab: 'chu_so_huu_huong_loi',
          noi_dung: `Số định danh cá nhân của Chủ sở hữu hưởng lợi dòng ${idx + 1} phải gồm đúng 12 chữ số.`,
        });
      }
    });
  }

  // 7. Người nộp hồ sơ / Người được ủy quyền
  if (hoso.nguoi_nop.la_nguoi_duoc_uy_quyen) {
    if (!hoso.nguoi_nop.ho_ten.trim()) {
      ketQua.push({
        muc_do: 'LOI',
        nhom_tab: 'nguoi_nop',
        noi_dung: 'Đã chọn nộp hồ sơ qua ủy quyền nhưng chưa nhập họ tên người được ủy quyền.',
      });
    }
    if (hoso.nguoi_nop.so_dinh_danh.trim() && !isValidCCCD(hoso.nguoi_nop.so_dinh_danh)) {
      ketQua.push({
        muc_do: 'LOI',
        nhom_tab: 'nguoi_nop',
        noi_dung: 'Số định danh cá nhân của người nộp hồ sơ / người được ủy quyền phải gồm đúng 12 chữ số.',
      });
    }
    if (hoso.nguoi_nop.email.trim() && !isValidEmail(hoso.nguoi_nop.email)) {
      ketQua.push({
        muc_do: 'LOI',
        nhom_tab: 'nguoi_nop',
        noi_dung: 'Email người nộp hồ sơ không đúng định dạng.',
      });
    }
    if (hoso.nguoi_nop.dien_thoai.trim() && !isValidVietnamPhone(hoso.nguoi_nop.dien_thoai)) {
      ketQua.push({
        muc_do: 'LOI',
        nhom_tab: 'nguoi_nop',
        noi_dung: 'Số điện thoại người nộp hồ sơ không đúng định dạng.',
      });
    }
  }

  return ketQua;
}

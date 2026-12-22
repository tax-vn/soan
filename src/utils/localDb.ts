/**
 * Lưu trữ 100% cục bộ bằng IndexedDB của trình duyệt:
 * - Bảng `dossiers`: Lưu toàn bộ hồ sơ khách hàng (CCCD, địa chỉ, vốn, thành viên...) — KHÔNG gửi ra máy chủ bên ngoài.
 * - Bảng `templates`: Lưu file nhị phân .docx mẫu gốc cùng thông tin phiên bản, thông tư, trạng thái hiệu lực.
 */

import type { VsicCatalogItem } from '../data/catalogs';
import type { BieuMauWord, HoSoKhachHang, ThongTinSauThanhLap } from '../types/dossier';
import { buildDefaultTemplates } from './sampleDocxBuilder';
import { addDaysIso } from './vietnamese';

const DB_NAME = 'PhapLyDKDN_LocalDB';
const DB_VERSION = 2;
const STORE_DOSSIERS = 'dossiers';
const STORE_TEMPLATES = 'templates';
const STORE_SETTINGS = 'settings';

export interface StoredVsicCatalog {
  key: 'vsic_catalog';
  sourceName: string;
  updatedAt: string;
  items: VsicCatalogItem[];
}

function openLocalDb(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    const req = indexedDB.open(DB_NAME, DB_VERSION);
    req.onupgradeneeded = () => {
      const db = req.result;
      if (!db.objectStoreNames.contains(STORE_DOSSIERS)) {
        db.createObjectStore(STORE_DOSSIERS, { keyPath: 'id' });
      }
      if (!db.objectStoreNames.contains(STORE_TEMPLATES)) {
        db.createObjectStore(STORE_TEMPLATES, { keyPath: 'id' });
      }
      if (!db.objectStoreNames.contains(STORE_SETTINGS)) {
        db.createObjectStore(STORE_SETTINGS, { keyPath: 'key' });
      }
    };
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
  });
}

function createId(prefix: string): string {
  return `${prefix}_${Date.now()}_${Math.random().toString(36).slice(2, 7)}`;
}

export function createDefaultSauThanhLap(todayIso?: string, isCoPhan = false): ThongTinSauThanhLap {
  const baseDate = todayIso || new Date().toISOString().slice(0, 10);
  const year = baseDate.slice(0, 4) || String(new Date().getFullYear());
  const nextFiveYear = String(Number(year) + 5);
  return {
    ngay_cap_gcn_dkdn: baseDate,
    han_gop_von_ngay: addDaysIso(baseDate, 90),
    ngan_hang_mo_tk: '',
    che_do_ke_toan: 'Thông tư 99/2025/TT-BTC',
    chuc_danh_ke_toan: 'Người phụ trách kế toán',
    trinh_do_ke_toan: 'Cử nhân Kế toán',
    ngay_bo_nhiem_gd: baseDate,
    ngay_bo_nhiem_kt: baseDate,
    nguoi_lap_so: '',
    ngay_cap_nhat_csh: baseDate,
    so_bb_hop: isCoPhan ? `01/${year}/BB-ĐHĐCĐ` : `01/${year}/BB-HĐTV`,
    so_nghi_quyet: isCoPhan ? `01/${year}/NQ-ĐHĐCĐ` : `01/${year}/NQ-HĐTV`,
    so_bb_hdqt: `01/${year}/BB-HĐQT`,
    so_nq_hdqt: `01/${year}/NQ-HĐQT`,
    so_qd_bo_nhiem_gd: isCoPhan ? `01/${year}/QĐ-HĐQT` : `01/${year}/QĐ-HĐTV`,
    so_qd_bo_nhiem_kt: `02/${year}/QĐ-GĐ`,
    gio_bat_dau: '08',
    phut_bat_dau: '30',
    gio_ket_thuc: '10',
    phut_ket_thuc: '30',
    chu_toa_hop: '',
    thu_ky_hop: '',
    chu_tich_hoi_dong: '',
    nhiem_ky_nam: '05',
    nhiem_ky_tu_nam: year,
    nhiem_ky_den_nam: nextFiveYear,
    ty_le_tan_thanh: '100',
    ty_le_khong_tan_thanh: '0',
    ty_le_y_kien_khac: '0',
    y_kien_khac: 'Không có',
    ban_kiem_phieu: '',
    danh_sach_hdqt: [],
    co_ban_kiem_soat: false,
    nhiem_ky_bks_nam: '05',
    danh_sach_bks: 'Không thành lập Ban kiểm soát theo Khoản 1 Điều 137 Luật Doanh nghiệp',
    thu_lao_hdqt_bks: 'Chưa hưởng thù lao trong năm tài chính đầu tiên',
    gio_bat_dau_hdqt: '10',
    phut_bat_dau_hdqt: '45',
    gio_ket_thuc_hdqt: '11',
    phut_ket_thuc_hdqt: '45',
    chu_toa_hdqt: '',
    thu_ky_hdqt: '',
    thoi_han_bo_nhiem_gd: '05',
    muc_luong_gd: 'Theo quy chế lương và hợp đồng lao động của công ty',
    co_phan_uu_dai: 0,
  };
}

/** Tạo một hồ sơ trống mới */
export function createBlankDossier(): HoSoKhachHang {
  const today = new Date().toISOString().slice(0, 10);
  const now = new Date().toISOString();
  return {
    id: createId('hs'),
    ten_hien_thi: 'Hồ sơ doanh nghiệp mới',
    ghi_chu_noi_bo: '',
    ngay_tao: now,
    ngay_cap_nhat: now,
    doanh_nghiep: {
      loai_hinh: 'TNHH_2TV',
      loai_ho_so: 'THANH_LAP_MOI',
      ma_so_doanh_nghiep: '',
      ten_cong_ty: '',
      ten_nuoc_ngoai: '',
      ten_viet_tat: '',
      so_nha_duong: '',
      xa_phuong: '',
      tinh_thanh_pho: 'Thành phố Hà Nội',
      dien_thoai: '',
      email: '',
      website: '',
      co_quan_tiep_nhan: 'Phòng Đăng ký kinh doanh - Sở Tài chính Thành phố Hà Nội',
      ngay_ky: today,
      noi_ky: 'Hà Nội',
    },
    nganh_nghe: [
      {
        id: createId('nn'),
        ma_nganh: '4690',
        ten_nganh: 'Bán buôn tổng hợp',
        chi_tiet: 'Chi tiết: Trừ các loại hàng hóa Nhà nước cấm kinh doanh',
        la_nganh_chinh: true,
      },
    ],
    von: {
      von_dieu_le: 1000000000,
      menh_gia_co_phan: 10000,
      tong_so_co_phan: 100000,
      phuong_thuc_gop_von: 'Tiền mặt hoặc chuyển khoản (Đồng Việt Nam)',
      thoi_han_gop_von: 'Trong thời hạn 90 ngày kể từ ngày được cấp GCN ĐKDN',
      nguon_von_ngan_sach: 0,
      nguon_von_tu_nhan: 1000000000,
      nguon_von_nuoc_ngoai: 0,
    },
    thanh_vien: [],
    nguoi_dai_dien: [],
    chu_so_huu_huong_loi: [],
    thue_ke_toan: {
      hinh_thuc_hach_toan: 'Hạch toán độc lập',
      phuong_phap_tinh_thue_gtgt: 'Khấu trừ',
      nam_tai_chinh_tu: '01/01',
      nam_tai_chinh_den: '31/12',
      tong_so_lao_dong_du_kien: 5,
      phuong_thuc_dong_bhxh: 'Hàng tháng',
      su_dung_hoa_don_dien_tu: true,
      ho_ten_ke_toan_truong: '',
      dien_thoai_ke_toan: '',
      so_dinh_danh_ke_toan: '',
      dia_chi_nhan_thong_bao_thue: '',
    },
    nguoi_nop: {
      la_nguoi_duoc_uy_quyen: false,
      ho_ten: '',
      ngay_sinh: '',
      gioi_tinh: 'Nam',
      so_dinh_danh: '',
      ngay_cap: '',
      noi_cap: 'Bộ Công an',
      dia_chi_lien_lac: '',
      dien_thoai: '',
      email: '',
      pham_vi_uy_quyen: 'Nộp hồ sơ, sửa đổi bổ sung (nếu có) và nhận kết quả đăng ký doanh nghiệp',
      thoi_han_uy_quyen: 'Kể từ ngày ký cho đến khi hoàn thành xong thủ tục đăng ký doanh nghiệp',
    },
    sau_thanh_lap: createDefaultSauThanhLap(today, false),
    truong_bo_sung: {},
  };
}

/** Tạo một hồ sơ mẫu hoàn chỉnh để người dùng thử xem trước & xuất file ngay */
export function createSampleDossier(): HoSoKhachHang {
  const today = new Date().toISOString().slice(0, 10);
  const now = new Date().toISOString();
  const tv1Id = 'tv_mau_1';
  const tv2Id = 'tv_mau_2';

  return {
    id: 'hs_mau_an_phat',
    ten_hien_thi: 'CÔNG TY TNHH CÔNG NGHỆ AN PHÁT (Hồ sơ mẫu)',
    ghi_chu_noi_bo: 'Hồ sơ mẫu tham khảo — có thể chỉnh sửa trực tiếp hoặc nhân bản cho khách hàng mới.',
    ngay_tao: now,
    ngay_cap_nhat: now,
    doanh_nghiep: {
      loai_hinh: 'TNHH_2TV',
      loai_ho_so: 'THANH_LAP_MOI',
      ma_so_doanh_nghiep: '',
      ten_cong_ty: 'CÔNG TY TNHH GIẢI PHÁP CÔNG NGHỆ AN PHÁT',
      ten_nuoc_ngoai: 'AN PHAT TECHNOLOGY SOLUTIONS COMPANY LIMITED',
      ten_viet_tat: 'ANPHAT_TECH',
      so_nha_duong: 'Số 18 Phố Lý Thường Kiệt',
      xa_phuong: 'Phường Cửa Nam',
      tinh_thanh_pho: 'Thành phố Hà Nội',
      dien_thoai: '0912345678',
      email: 'lienhe@anphattech.vn',
      website: 'https://anphattech.vn',
      co_quan_tiep_nhan: 'Phòng Đăng ký kinh doanh - Sở Tài chính Thành phố Hà Nội',
      ngay_ky: today,
      noi_ky: 'Hà Nội',
    },
    nganh_nghe: [
      {
        id: 'nn_mau_1',
        ma_nganh: '6219',
        ten_nganh: 'Lập trình máy tính khác',
        chi_tiet: 'Chi tiết: Thiết kế, lập trình phần mềm quản trị doanh nghiệp',
        la_nganh_chinh: true,
      },
      {
        id: 'nn_mau_2',
        ma_nganh: '6220',
        ten_nganh: 'Tư vấn máy tính và quản lý cơ sở hạ tầng máy tính',
        chi_tiet: '',
        la_nganh_chinh: false,
      },
      {
        id: 'nn_mau_3',
        ma_nganh: '4651',
        ten_nganh: 'Bán buôn máy tính, thiết bị ngoại vi và phần mềm',
        chi_tiet: '',
        la_nganh_chinh: false,
      },
    ],
    von: {
      von_dieu_le: 2000000000,
      menh_gia_co_phan: 10000,
      tong_so_co_phan: 200000,
      phuong_thuc_gop_von: 'Tiền mặt hoặc chuyển khoản (Đồng Việt Nam)',
      thoi_han_gop_von: 'Trong thời hạn 90 ngày kể từ ngày được cấp GCN ĐKDN',
      nguon_von_ngan_sach: 0,
      nguon_von_tu_nhan: 2000000000,
      nguon_von_nuoc_ngoai: 0,
    },
    thanh_vien: [
      {
        id: tv1Id,
        loai_chu_the: 'CA_NHAN',
        ho_ten: 'Nguyễn Văn An',
        ngay_sinh: '1988-05-14',
        gioi_tinh: 'Nam',
        dan_toc: 'Kinh',
        quoc_tich: 'Việt Nam',
        so_dinh_danh: '001088012345',
        ngay_cap_giay_to: '2022-04-10',
        noi_cap_giay_to: 'Cục Cảnh sát QLHC về TTXH',
        dia_chi_thuong_tru: 'Số 24 Phố Kim Mã, Phường Giảng Võ, Thành phố Hà Nội',
        dia_chi_lien_lac: 'Số 24 Phố Kim Mã, Phường Giảng Võ, Thành phố Hà Nội',
        nguoi_dai_dien_uy_quyen: '',
        so_dinh_danh_ndd_uq: '',
        chuc_vu_ndd_uq: '',
        so_von_gop: 1200000000,
        so_co_phan: 120000,
        loai_co_phan: 'Cổ phần phổ thông',
        ty_le_gop_von: 60,
        loai_tai_san_gop: 'Đồng Việt Nam',
        thoi_han_gop: 'Trong 90 ngày kể từ ngày cấp GCN ĐKDN',
        ghi_chu: '',
      },
      {
        id: tv2Id,
        loai_chu_the: 'CA_NHAN',
        ho_ten: 'Trần Thị Minh Châu',
        ngay_sinh: '1991-11-22',
        gioi_tinh: 'Nữ',
        dan_toc: 'Kinh',
        quoc_tich: 'Việt Nam',
        so_dinh_danh: '001191067890',
        ngay_cap_giay_to: '2023-01-18',
        noi_cap_giay_to: 'Cục Cảnh sát QLHC về TTXH',
        dia_chi_thuong_tru: 'Số 102 Phố Thái Hà, Phường Đống Đa, Thành phố Hà Nội',
        dia_chi_lien_lac: 'Số 102 Phố Thái Hà, Phường Đống Đa, Thành phố Hà Nội',
        nguoi_dai_dien_uy_quyen: '',
        so_dinh_danh_ndd_uq: '',
        chuc_vu_ndd_uq: '',
        so_von_gop: 800000000,
        so_co_phan: 80000,
        loai_co_phan: 'Cổ phần phổ thông',
        ty_le_gop_von: 40,
        loai_tai_san_gop: 'Đồng Việt Nam',
        thoi_han_gop: 'Trong 90 ngày kể từ ngày cấp GCN ĐKDN',
        ghi_chu: '',
      },
    ],
    nguoi_dai_dien: [
      {
        id: 'ndd_mau_1',
        lien_ket_thanh_vien_id: tv1Id,
        ho_ten: 'Nguyễn Văn An',
        chuc_danh: 'Giám đốc',
        gioi_tinh: 'Nam',
        ngay_sinh: '1988-05-14',
        dan_toc: 'Kinh',
        quoc_tich: 'Việt Nam',
        so_dinh_danh: '001088012345',
        dia_chi_thuong_tru: 'Số 24 Phố Kim Mã, Phường Giảng Võ, Thành phố Hà Nội',
        dia_chi_lien_lac: 'Số 24 Phố Kim Mã, Phường Giảng Võ, Thành phố Hà Nội',
        dien_thoai: '0912345678',
        email: 'an.nguyen@anphattech.vn',
      },
    ],
    chu_so_huu_huong_loi: [
      {
        id: 'csh_mau_1',
        ho_ten: 'Nguyễn Văn An',
        ngay_sinh: '1988-05-14',
        gioi_tinh: 'Nam',
        quoc_tich: 'Việt Nam',
        dan_toc: 'Kinh',
        so_dinh_danh: '001088012345',
        dia_chi_lien_lac: 'Số 24 Phố Kim Mã, Phường Giảng Võ, Thành phố Hà Nội',
        ty_le_so_huu_truc_tiep: 60,
        ty_le_so_huu_gian_tiep: 0,
        quyen_chi_phoi: 'Sở hữu trực tiếp từ 25% vốn điều lệ trở lên',
      },
      {
        id: 'csh_mau_2',
        ho_ten: 'Trần Thị Minh Châu',
        ngay_sinh: '1991-11-22',
        gioi_tinh: 'Nữ',
        quoc_tich: 'Việt Nam',
        dan_toc: 'Kinh',
        so_dinh_danh: '001191067890',
        dia_chi_lien_lac: 'Số 102 Phố Thái Hà, Phường Đống Đa, Thành phố Hà Nội',
        ty_le_so_huu_truc_tiep: 40,
        ty_le_so_huu_gian_tiep: 0,
        quyen_chi_phoi: 'Sở hữu trực tiếp từ 25% vốn điều lệ trở lên',
      },
    ],
    thue_ke_toan: {
      hinh_thuc_hach_toan: 'Hạch toán độc lập',
      phuong_phap_tinh_thue_gtgt: 'Khấu trừ',
      nam_tai_chinh_tu: '01/01',
      nam_tai_chinh_den: '31/12',
      tong_so_lao_dong_du_kien: 8,
      phuong_thuc_dong_bhxh: 'Hàng tháng',
      su_dung_hoa_don_dien_tu: true,
      ho_ten_ke_toan_truong: 'Phạm Thu Hà',
      dien_thoai_ke_toan: '0987654321',
      so_dinh_danh_ke_toan: '001192045678',
      dia_chi_nhan_thong_bao_thue: 'Số 18 Phố Lý Thường Kiệt, Phường Cửa Nam, Thành phố Hà Nội',
    },
    nguoi_nop: {
      la_nguoi_duoc_uy_quyen: true,
      ho_ten: 'Lê Hoàng Nam',
      ngay_sinh: '1994-08-03',
      gioi_tinh: 'Nam',
      so_dinh_danh: '034094008899',
      ngay_cap: '2022-07-12',
      noi_cap: 'Cục Cảnh sát QLHC về TTXH',
      dia_chi_lien_lac: 'Số 55 Đường Xuân Thủy, Phường Cầu Giấy, Thành phố Hà Nội',
      dien_thoai: '0977889900',
      email: 'nam.le@dichvuphaply.vn',
      pham_vi_uy_quyen: 'Nộp hồ sơ, tiếp nhận thông báo sửa đổi bổ sung (nếu có) và nhận kết quả đăng ký doanh nghiệp',
      thoi_han_uy_quyen: 'Kể từ ngày ký đến khi hoàn tất việc nhận Giấy chứng nhận đăng ký doanh nghiệp',
    },
    sau_thanh_lap: {
      ...createDefaultSauThanhLap(today, false),
      ngan_hang_mo_tk: 'Ngân hàng TMCP Ngoại thương Việt Nam (Vietcombank) - Chi nhánh Hà Nội',
      chu_toa_hop: 'Nguyễn Văn An',
      thu_ky_hop: 'Trần Thị Minh Châu',
      chu_tich_hoi_dong: 'Nguyễn Văn An',
      nguoi_lap_so: 'Phạm Thu Hà',
    },
    truong_bo_sung: {},
  };
}

export async function getAllDossiers(): Promise<HoSoKhachHang[]> {
  const db = await openLocalDb();
  return new Promise((resolve, reject) => {
    const tx = db.transaction(STORE_DOSSIERS, 'readonly');
    const store = tx.objectStore(STORE_DOSSIERS);
    const req = store.getAll();
    req.onsuccess = () => {
      const list = (req.result as HoSoKhachHang[]).sort((a, b) =>
        b.ngay_cap_nhat.localeCompare(a.ngay_cap_nhat)
      );
      resolve(list);
    };
    req.onerror = () => reject(req.error);
  });
}

export async function saveDossier(hoso: HoSoKhachHang): Promise<void> {
  const db = await openLocalDb();
  const updated: HoSoKhachHang = {
    ...hoso,
    ten_hien_thi:
      hoso.doanh_nghiep.ten_cong_ty.trim() || hoso.ten_hien_thi || 'Hồ sơ chưa đặt tên',
    ngay_cap_nhat: new Date().toISOString(),
  };
  return new Promise((resolve, reject) => {
    const tx = db.transaction(STORE_DOSSIERS, 'readwrite');
    tx.objectStore(STORE_DOSSIERS).put(updated);
    tx.oncomplete = () => resolve();
    tx.onerror = () => reject(tx.error);
  });
}

export async function deleteDossier(id: string): Promise<void> {
  const db = await openLocalDb();
  return new Promise((resolve, reject) => {
    const tx = db.transaction(STORE_DOSSIERS, 'readwrite');
    tx.objectStore(STORE_DOSSIERS).delete(id);
    tx.oncomplete = () => resolve();
    tx.onerror = () => reject(tx.error);
  });
}

export async function getAllTemplates(): Promise<BieuMauWord[]> {
  const db = await openLocalDb();
  return new Promise((resolve, reject) => {
    const tx = db.transaction(STORE_TEMPLATES, 'readonly');
    const req = tx.objectStore(STORE_TEMPLATES).getAll();
    req.onsuccess = () => {
      const list = (req.result as BieuMauWord[]).sort((a, b) =>
        b.ngay_tai_len.localeCompare(a.ngay_tai_len)
      );
      resolve(list);
    };
    req.onerror = () => reject(req.error);
  });
}

export async function saveTemplate(tpl: BieuMauWord): Promise<void> {
  const db = await openLocalDb();
  return new Promise((resolve, reject) => {
    const tx = db.transaction(STORE_TEMPLATES, 'readwrite');
    tx.objectStore(STORE_TEMPLATES).put(tpl);
    tx.oncomplete = () => resolve();
    tx.onerror = () => reject(tx.error);
  });
}

export async function deleteTemplate(id: string): Promise<void> {
  const db = await openLocalDb();
  return new Promise((resolve, reject) => {
    const tx = db.transaction(STORE_TEMPLATES, 'readwrite');
    tx.objectStore(STORE_TEMPLATES).delete(id);
    tx.oncomplete = () => resolve();
    tx.onerror = () => reject(tx.error);
  });
}

export async function getCustomVsicCatalog(): Promise<StoredVsicCatalog | null> {
  const db = await openLocalDb();
  return new Promise((resolve, reject) => {
    const tx = db.transaction(STORE_SETTINGS, 'readonly');
    const req = tx.objectStore(STORE_SETTINGS).get('vsic_catalog');
    req.onsuccess = () => resolve((req.result as StoredVsicCatalog) || null);
    req.onerror = () => reject(req.error);
  });
}

export async function saveCustomVsicCatalog(
  sourceName: string,
  items: VsicCatalogItem[]
): Promise<StoredVsicCatalog> {
  const db = await openLocalDb();
  const payload: StoredVsicCatalog = {
    key: 'vsic_catalog',
    sourceName,
    updatedAt: new Date().toISOString(),
    items,
  };
  return new Promise((resolve, reject) => {
    const tx = db.transaction(STORE_SETTINGS, 'readwrite');
    tx.objectStore(STORE_SETTINGS).put(payload);
    tx.oncomplete = () => resolve(payload);
    tx.onerror = () => reject(tx.error);
  });
}

export async function clearCustomVsicCatalog(): Promise<void> {
  const db = await openLocalDb();
  return new Promise((resolve, reject) => {
    const tx = db.transaction(STORE_SETTINGS, 'readwrite');
    tx.objectStore(STORE_SETTINGS).delete('vsic_catalog');
    tx.oncomplete = () => resolve();
    tx.onerror = () => reject(tx.error);
  });
}

/**
 * Xóa sạch toàn bộ hồ sơ khách hàng, biểu mẫu và danh mục mã ngành đã lưu trong IndexedDB trên máy hiện tại
 */
export async function clearAllLocalData(): Promise<void> {
  const db = await openLocalDb();
  return new Promise((resolve, reject) => {
    const tx = db.transaction([STORE_DOSSIERS, STORE_TEMPLATES, STORE_SETTINGS], 'readwrite');
    tx.objectStore(STORE_DOSSIERS).clear();
    tx.objectStore(STORE_TEMPLATES).clear();
    tx.objectStore(STORE_SETTINGS).clear();
    tx.oncomplete = () => resolve();
    tx.onerror = () => reject(tx.error);
  });
}

/**
 * Khởi tạo dữ liệu lần đầu nếu cơ sở dữ liệu cục bộ còn trống
 */
export async function seedInitialLocalData(): Promise<{
  dossiers: HoSoKhachHang[];
  templates: BieuMauWord[];
}> {
  let dossiers = await getAllDossiers();
  let templates = await getAllTemplates();

  const defaults = buildDefaultTemplates();
  const SEED_VERSION_KEY = 'phaply_dkdn_default_tpl_ver';
  const CURRENT_SEED_VERSION = '2026-12-22-tt121-2026-tt68-2025';
  let lastSeededVersion: string | null = null;
  try {
    lastSeededVersion = localStorage.getItem(SEED_VERSION_KEY);
  } catch {
    // Bỏ qua nếu trình duyệt chặn localStorage
  }

  if (templates.length === 0) {
    for (const tpl of defaults) {
      await saveTemplate(tpl);
    }
    templates = await getAllTemplates();
  } else {
    const existingById = new Map(templates.map((t) => [t.id, t]));
    let updatedAny = false;
    for (const defTpl of defaults) {
      const existing = existingById.get(defTpl.id);
      if (existing && existing.la_mau_mac_dinh && existing.phien_ban !== defTpl.phien_ban) {
        await saveTemplate({
          ...defTpl,
          trang_thai: existing.trang_thai,
          ap_dung_nghiep_vu: defTpl.ap_dung_nghiep_vu,
          ap_dung_loai_hinh: defTpl.ap_dung_loai_hinh,
        });
        updatedAny = true;
      } else if (existing && existing.la_mau_mac_dinh && existing.ap_dung_nghiep_vu === undefined) {
        await saveTemplate({
          ...existing,
          ap_dung_nghiep_vu: defTpl.ap_dung_nghiep_vu,
        });
        updatedAny = true;
      } else if (!existing && lastSeededVersion !== CURRENT_SEED_VERSION) {
        await saveTemplate(defTpl);
        updatedAny = true;
      }
    }
    if (lastSeededVersion !== CURRENT_SEED_VERSION) {
      for (const oldId of ['tpl_giay_de_nghi_v1', 'tpl_danh_sach_tv_v1']) {
        const oldTpl = existingById.get(oldId);
        if (oldTpl && oldTpl.la_mau_mac_dinh) {
          await deleteTemplate(oldId);
          updatedAny = true;
        }
      }
    }
    if (updatedAny) {
      templates = await getAllTemplates();
    }
  }

  try {
    localStorage.setItem(SEED_VERSION_KEY, CURRENT_SEED_VERSION);
  } catch {
    // Bỏ qua
  }

  if (dossiers.length === 0) {
    const sample = createSampleDossier();
    await saveDossier(sample);
    dossiers = await getAllDossiers();
  }

  return { dossiers, templates };
}

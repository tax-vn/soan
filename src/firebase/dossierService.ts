import type { User } from 'firebase/auth';
import {
  collection,
  deleteDoc,
  doc,
  getDoc,
  getDocs,
  limit,
  query,
  serverTimestamp,
  setDoc,
  updateDoc,
  where,
} from 'firebase/firestore';
import type { HoSoKhachHang } from '../types/dossier';
import { db, handleFirestoreError, OperationType } from './config';

// Verbatim constants synchronized with firebase-blueprint.json & firestore.rules
const VALID_ID_REGEX = /^[a-zA-Z0-9_\-]+$/;
const MAX_ID_LEN = 128;

const ALLOWED_LOAI_HINH = new Set(['DNTN', 'TNHH_1TV', 'TNHH_2TV', 'CO_PHAN', 'HOP_DANH']);
const ALLOWED_LOAI_HO_SO = new Set([
  // 1. Hồ sơ Sở Tài chính
  'THANH_LAP_MOI',
  'THAY_DOI_NOI_DUNG',
  'GIAI_THE',
  'TAM_NGUNG',
  'HOAT_DONG_TRO_LAI',
  'CAP_LAI_GP',
  'SAU_THANH_LAP',
  'STC_KHAC',
  // 2. Hồ sơ Bảo hiểm xã hội
  'BHXH_TK3_DON_VI',
  'BHXH_HD_LAO_DONG',
  'BHXH_HD_GIAO_KHOAN',
  'BHXH_TANG_GIAM',
  'BHXH_KHAC',
  // 3. Hồ sơ Cơ quan Thuế
  'THUE_BO_NHIEM_KE_TOAN',
  'THUE_BO_NHIEM_GIAM_DOC',
  'THUE_HD_THUE_MUON',
  'THUE_CHAM_DUT_MST',
  'THUE_HAI_QUAN',
  'THUE_KHAC',
]);

function str(val: unknown, maxLen: number, fallback = ''): string {
  const s = typeof val === 'string' ? val : fallback;
  return s.length > maxLen ? s.slice(0, maxLen) : s;
}

function nonNegNum(val: unknown, fallback = 0): number {
  const n = typeof val === 'number' && Number.isFinite(val) ? val : fallback;
  return n < 0 ? 0 : n;
}

function stripUndefinedDeep<T>(value: T): T {
  if (Array.isArray(value)) {
    return value.map((item) => stripUndefinedDeep(item)) as unknown as T;
  }
  if (value && typeof value === 'object') {
    const out: Record<string, unknown> = {};
    for (const [k, v] of Object.entries(value as Record<string, unknown>)) {
      if (v !== undefined) {
        out[k] = stripUndefinedDeep(v);
      }
    }
    return out as T;
  }
  return value;
}

export function sanitizeFirestoreId(rawId: string, prefix = 'hs'): string {
  const cleaned = rawId.replace(/[^a-zA-Z0-9_\-]/g, '_').slice(0, MAX_ID_LEN);
  if (cleaned.length > 0 && VALID_ID_REGEX.test(cleaned)) {
    return cleaned;
  }
  return `${prefix}_${Date.now()}_${Math.random().toString(36).slice(2, 7)}`;
}

function sanitizeDossierFields(hoso: HoSoKhachHang) {
  const dn = hoso.doanh_nghiep;
  const von = hoso.von;
  const thue = hoso.thue_ke_toan;
  const nop = hoso.nguoi_nop;

  const loaiHinh = ALLOWED_LOAI_HINH.has(dn.loai_hinh) ? dn.loai_hinh : 'TNHH_2TV';
  const loaiHoSo = ALLOWED_LOAI_HO_SO.has(dn.loai_ho_so) ? dn.loai_ho_so : 'THANH_LAP_MOI';

  const truongBoSungEntries = Object.entries(hoso.truong_bo_sung || {}).slice(0, 100);
  const truongBoSung: Record<string, string> = {};
  for (const [k, v] of truongBoSungEntries) {
    truongBoSung[str(k, 100)] = str(v, 2000);
  }

  const nowIso = new Date().toISOString();
  const base: Record<string, unknown> = {
    ten_hien_thi:
      str(dn.ten_cong_ty?.trim() || hoso.ten_hien_thi?.trim(), 300) || 'Hồ sơ chưa đặt tên',
    ghi_chu_noi_bo: str(hoso.ghi_chu_noi_bo, 5000),
    ngay_cap_nhat: str(hoso.ngay_cap_nhat || nowIso, 40) || nowIso,
    doanh_nghiep: {
      loai_hinh: loaiHinh,
      loai_ho_so: loaiHoSo,
      ma_so_doanh_nghiep: str(dn.ma_so_doanh_nghiep, 40),
      ten_cong_ty: str(dn.ten_cong_ty, 300),
      ten_nuoc_ngoai: str(dn.ten_nuoc_ngoai, 300),
      ten_viet_tat: str(dn.ten_viet_tat, 120),
      so_nha_duong: str(dn.so_nha_duong, 300),
      xa_phuong: str(dn.xa_phuong, 150),
      tinh_thanh_pho: str(dn.tinh_thanh_pho, 150),
      dien_thoai: str(dn.dien_thoai, 40),
      email: str(dn.email, 254),
      website: str(dn.website, 300),
      co_quan_tiep_nhan: str(dn.co_quan_tiep_nhan, 300),
      ngay_ky: str(dn.ngay_ky, 30),
      noi_ky: str(dn.noi_ky, 150),
    },
    nganh_nghe: stripUndefinedDeep((hoso.nganh_nghe || []).slice(0, 200)),
    von: {
      von_dieu_le: nonNegNum(von.von_dieu_le),
      menh_gia_co_phan: nonNegNum(von.menh_gia_co_phan, 10000),
      tong_so_co_phan: nonNegNum(von.tong_so_co_phan),
      phuong_thuc_gop_von: str(von.phuong_thuc_gop_von, 300),
      thoi_han_gop_von: str(von.thoi_han_gop_von, 300),
      nguon_von_ngan_sach: nonNegNum(von.nguon_von_ngan_sach),
      nguon_von_tu_nhan: nonNegNum(von.nguon_von_tu_nhan),
      nguon_von_nuoc_ngoai: nonNegNum(von.nguon_von_nuoc_ngoai),
    },
    thanh_vien: stripUndefinedDeep((hoso.thanh_vien || []).slice(0, 200)),
    nguoi_dai_dien: stripUndefinedDeep((hoso.nguoi_dai_dien || []).slice(0, 50)),
    chu_so_huu_huong_loi: stripUndefinedDeep((hoso.chu_so_huu_huong_loi || []).slice(0, 100)),
    thue_ke_toan: {
      hinh_thuc_hach_toan: str(thue.hinh_thuc_hach_toan, 80, 'Hạch toán độc lập'),
      phuong_phap_tinh_thue_gtgt: str(thue.phuong_phap_tinh_thue_gtgt, 80, 'Khấu trừ'),
      nam_tai_chinh_tu: str(thue.nam_tai_chinh_tu, 20, '01/01'),
      nam_tai_chinh_den: str(thue.nam_tai_chinh_den, 20, '31/12'),
      tong_so_lao_dong_du_kien: nonNegNum(thue.tong_so_lao_dong_du_kien),
      phuong_thuc_dong_bhxh: str(thue.phuong_thuc_dong_bhxh, 60, 'Hàng tháng'),
      su_dung_hoa_don_dien_tu: Boolean(thue.su_dung_hoa_don_dien_tu),
      ho_ten_ke_toan_truong: str(thue.ho_ten_ke_toan_truong, 150),
      dien_thoai_ke_toan: str(thue.dien_thoai_ke_toan, 40),
      so_dinh_danh_ke_toan: str(thue.so_dinh_danh_ke_toan, 40),
      dia_chi_nhan_thong_bao_thue: str(thue.dia_chi_nhan_thong_bao_thue, 400),
    },
    nguoi_nop: {
      la_nguoi_duoc_uy_quyen: Boolean(nop.la_nguoi_duoc_uy_quyen),
      ho_ten: str(nop.ho_ten, 150),
      ngay_sinh: str(nop.ngay_sinh, 30),
      gioi_tinh: str(nop.gioi_tinh, 20, 'Nam'),
      so_dinh_danh: str(nop.so_dinh_danh, 40),
      ngay_cap: str(nop.ngay_cap, 30),
      noi_cap: str(nop.noi_cap, 200),
      dia_chi_lien_lac: str(nop.dia_chi_lien_lac, 400),
      dien_thoai: str(nop.dien_thoai, 40),
      email: str(nop.email, 254),
      pham_vi_uy_quyen: str(nop.pham_vi_uy_quyen, 1000),
      thoi_han_uy_quyen: str(nop.thoi_han_uy_quyen, 500),
    },
    truong_bo_sung: truongBoSung,
  };

  if (hoso.sau_thanh_lap && typeof hoso.sau_thanh_lap === 'object') {
    const cleanedPostInc = stripUndefinedDeep(hoso.sau_thanh_lap);
    const limitedEntries = Object.entries(cleanedPostInc).slice(0, 60);
    base.sau_thanh_lap = Object.fromEntries(limitedEntries);
  }

  return base;
}

/**
 * Ensures the Master Gate user profile document exists at /users/{uid}.
 */
export async function ensureUserProfile(user: User): Promise<void> {
  const uid = user.uid;
  const userPath = `users/${uid}`;
  const userRef = doc(db, 'users', uid);

  let exists = false;
  try {
    const snap = await getDoc(userRef);
    exists = snap.exists();
  } catch (error) {
    handleFirestoreError(error, OperationType.GET, userPath);
  }

  const profileFields = {
    displayName: str(user.displayName, 120),
    email: str(user.email, 254),
    photoURL: str(user.photoURL, 500),
  };

  if (!exists) {
    try {
      await setDoc(userRef, {
        uid,
        ...profileFields,
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp(),
      });
    } catch (error) {
      handleFirestoreError(error, OperationType.CREATE, userPath);
    }
  } else {
    try {
      await updateDoc(userRef, {
        ...profileFields,
        updatedAt: serverTimestamp(),
      });
    } catch (error) {
      handleFirestoreError(error, OperationType.UPDATE, userPath);
    }
  }
}

/**
 * Loads up to 100 cloud dossiers belonging to the authenticated user.
 */
export async function fetchUserDossiers(uid: string): Promise<HoSoKhachHang[]> {
  const collectionPath = `users/${uid}/dossiers`;
  try {
    const q = query(
      collection(db, 'users', uid, 'dossiers'),
      where('ownerId', '==', uid),
      limit(100)
    );
    const snapshot = await getDocs(q);
    const dossiers: HoSoKhachHang[] = snapshot.docs.map((docSnap) => {
      const data = docSnap.data();
      return {
        id: String(data.id || docSnap.id),
        ten_hien_thi: String(data.ten_hien_thi || 'Hồ sơ chưa đặt tên'),
        ghi_chu_noi_bo: String(data.ghi_chu_noi_bo || ''),
        ngay_tao: String(data.ngay_tao || new Date().toISOString()),
        ngay_cap_nhat: String(data.ngay_cap_nhat || new Date().toISOString()),
        doanh_nghiep: data.doanh_nghiep,
        nganh_nghe: Array.isArray(data.nganh_nghe) ? data.nganh_nghe : [],
        von: data.von,
        thanh_vien: Array.isArray(data.thanh_vien) ? data.thanh_vien : [],
        nguoi_dai_dien: Array.isArray(data.nguoi_dai_dien) ? data.nguoi_dai_dien : [],
        chu_so_huu_huong_loi: Array.isArray(data.chu_so_huu_huong_loi)
          ? data.chu_so_huu_huong_loi
          : [],
        thue_ke_toan: data.thue_ke_toan,
        nguoi_nop: data.nguoi_nop,
        sau_thanh_lap: data.sau_thanh_lap,
        truong_bo_sung:
          data.truong_bo_sung && typeof data.truong_bo_sung === 'object'
            ? data.truong_bo_sung
            : {},
      } as HoSoKhachHang;
    });

    return dossiers.sort((a, b) => b.ngay_cap_nhat.localeCompare(a.ngay_cap_nhat));
  } catch (error) {
    handleFirestoreError(error, OperationType.LIST, collectionPath);
  }
}

/**
 * Creates or updates a single user-owned dossier in Firestore.
 * Uses knownCloudIds to avoid unnecessary extra getDoc reads during routine updates.
 */
export async function saveCloudDossier(
  uid: string,
  hoso: HoSoKhachHang,
  knownCloudIds?: Set<string>
): Promise<string> {
  const safeId = sanitizeFirestoreId(hoso.id);
  const docPath = `users/${uid}/dossiers/${safeId}`;
  const docRef = doc(db, 'users', uid, 'dossiers', safeId);
  const mutableFields = sanitizeDossierFields(hoso);

  let docExists = knownCloudIds?.has(safeId) ?? false;
  if (!docExists) {
    try {
      const snap = await getDoc(docRef);
      docExists = snap.exists();
    } catch (error) {
      handleFirestoreError(error, OperationType.GET, docPath);
    }
  }

  if (docExists) {
    try {
      await updateDoc(docRef, {
        ...mutableFields,
        updatedAt: serverTimestamp(),
      });
      knownCloudIds?.add(safeId);
      return safeId;
    } catch (error) {
      const code =
        typeof error === 'object' && error !== null && 'code' in error
          ? String((error as { code?: unknown }).code)
          : '';
      if (code !== 'not-found') {
        handleFirestoreError(error, OperationType.UPDATE, docPath);
      }
      // Fall through to create if deleted concurrently on another device
    }
  }

  const nowIso = new Date().toISOString();
  try {
    await setDoc(docRef, {
      id: safeId,
      ownerId: uid,
      ngay_tao: str(hoso.ngay_tao || nowIso, 40) || nowIso,
      ...mutableFields,
      createdAt: serverTimestamp(),
      updatedAt: serverTimestamp(),
    });
    knownCloudIds?.add(safeId);
    return safeId;
  } catch (error) {
    handleFirestoreError(error, OperationType.CREATE, docPath);
  }
}

/**
 * Deletes a user-owned dossier document from Firestore.
 */
export async function deleteCloudDossier(
  uid: string,
  dossierId: string,
  knownCloudIds?: Set<string>
): Promise<void> {
  const safeId = sanitizeFirestoreId(dossierId);
  const docPath = `users/${uid}/dossiers/${safeId}`;
  const docRef = doc(db, 'users', uid, 'dossiers', safeId);
  try {
    await deleteDoc(docRef);
    knownCloudIds?.delete(safeId);
  } catch (error) {
    handleFirestoreError(error, OperationType.DELETE, docPath);
  }
}

import type { User } from 'firebase/auth';
import {
  collection,
  deleteDoc,
  doc,
  getDoc,
  getDocFromServer,
  getDocs,
  limit,
  query,
  serverTimestamp,
  setDoc,
  updateDoc,
  where,
} from 'firebase/firestore';
import type { HoSoKhachHang } from '../types/dossier';
import { auth, db, handleFirestoreError, OperationType } from './config';

// Verbatim constants synchronized with firebase-blueprint.json & firestore.rules
const VALID_ID_REGEX = /^[a-zA-Z0-9_\-]+$/;
const MAX_ID_LEN = 128;

// Per-document serialization map to prevent concurrent create/update races on the same dossier
const inFlightDossierOps = new Map<string, Promise<unknown>>();

function runSerializedByKey<T>(key: string, task: () => Promise<T>): Promise<T> {
  const previous = inFlightDossierOps.get(key) ?? Promise.resolve();
  const next = previous.catch(() => undefined).then(task);
  const cleanup = next.finally(() => {
    if (inFlightDossierOps.get(key) === cleanup) {
      inFlightDossierOps.delete(key);
    }
  });
  inFlightDossierOps.set(key, cleanup);
  return next;
}

function getFirebaseErrorCode(error: unknown): string {
  return typeof error === 'object' && error !== null && 'code' in error
    ? String((error as { code?: unknown }).code)
    : '';
}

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

const utf8Encoder = new TextEncoder();

function truncateUtf8(input: string, maxBytes: number): string {
  if (maxBytes <= 0) return '';
  if (utf8Encoder.encode(input).length <= maxBytes) return input;
  let end = Math.min(input.length, maxBytes);
  let slice = input.slice(0, end);
  while (end > 0 && utf8Encoder.encode(slice).length > maxBytes) {
    end -= Math.max(1, Math.ceil((utf8Encoder.encode(slice).length - maxBytes) / 3));
    slice = input.slice(0, end);
  }
  return slice;
}

function str(val: unknown, maxLen: number, fallback = ''): string {
  const s = typeof val === 'string' ? val : fallback;
  return truncateUtf8(s, maxLen);
}

function nonNegNum(val: unknown, fallback = 0): number {
  const coerced =
    typeof val === 'number'
      ? val
      : typeof val === 'string' && val.trim() !== ''
      ? Number(val)
      : NaN;
  const n = Number.isFinite(coerced) ? coerced : fallback;
  return n < 0 ? 0 : n;
}

function sanitizeMapList(arr: unknown, maxLen: number): Record<string, unknown>[] {
  if (!Array.isArray(arr)) return [];
  const onlyMaps = arr.filter(
    (item): item is Record<string, unknown> =>
      item !== null && typeof item === 'object' && !Array.isArray(item)
  );
  return stripUndefinedDeep(onlyMaps.slice(0, maxLen));
}

function stripUndefinedDeep<T>(value: T): T {
  if (typeof value === 'number') {
    return (Number.isFinite(value) ? value : 0) as unknown as T;
  }
  if (Array.isArray(value)) {
    return value
      .filter((item) => item !== undefined)
      .map((item) => stripUndefinedDeep(item)) as unknown as T;
  }
  if (value && typeof value === 'object') {
    const out: Record<string, unknown> = {};
    for (const [k, v] of Object.entries(value as Record<string, unknown>)) {
      if (k !== '' && v !== undefined) {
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
  const dn = (hoso.doanh_nghiep || {}) as Partial<HoSoKhachHang['doanh_nghiep']>;
  const von = (hoso.von || {}) as Partial<HoSoKhachHang['von']>;
  const thue = (hoso.thue_ke_toan || {}) as Partial<HoSoKhachHang['thue_ke_toan']>;
  const nop = (hoso.nguoi_nop || {}) as Partial<HoSoKhachHang['nguoi_nop']>;

  const loaiHinh =
    typeof dn.loai_hinh === 'string' && ALLOWED_LOAI_HINH.has(dn.loai_hinh)
      ? dn.loai_hinh
      : 'TNHH_2TV';
  const loaiHoSo =
    typeof dn.loai_ho_so === 'string' && ALLOWED_LOAI_HO_SO.has(dn.loai_ho_so)
      ? dn.loai_ho_so
      : 'THANH_LAP_MOI';

  const truongBoSungRaw =
    hoso.truong_bo_sung &&
    typeof hoso.truong_bo_sung === 'object' &&
    !Array.isArray(hoso.truong_bo_sung)
      ? hoso.truong_bo_sung
      : {};
  const truongBoSungEntries = Object.entries(truongBoSungRaw).slice(0, 100);
  const truongBoSung: Record<string, string> = {};
  for (const [k, v] of truongBoSungEntries) {
    const safeKey = str(k, 100).trim();
    if (!safeKey) continue;
    truongBoSung[safeKey] = str(v, 2000);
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
    nganh_nghe: sanitizeMapList(hoso.nganh_nghe, 200),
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
    thanh_vien: sanitizeMapList(hoso.thanh_vien, 200),
    nguoi_dai_dien: sanitizeMapList(hoso.nguoi_dai_dien, 50),
    chu_so_huu_huong_loi: sanitizeMapList(hoso.chu_so_huu_huong_loi, 100),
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

  if (
    hoso.sau_thanh_lap &&
    typeof hoso.sau_thanh_lap === 'object' &&
    !Array.isArray(hoso.sau_thanh_lap)
  ) {
    const cleanedPostInc = stripUndefinedDeep(hoso.sau_thanh_lap);
    const limitedEntries = Object.entries(cleanedPostInc).slice(0, 60);
    base.sau_thanh_lap = Object.fromEntries(limitedEntries);
  }

  if (
    hoso.bang_luong &&
    typeof hoso.bang_luong === 'object' &&
    !Array.isArray(hoso.bang_luong)
  ) {
    const bl = hoso.bang_luong;
    const cheDoMucTieu =
      bl.che_do_muc_tieu === 'TONG_GROSS' ? 'TONG_GROSS' : 'TONG_CHI_PHI_DN';
    const cheDoThu7 =
      bl.che_do_thu_7 === 'NGHI' || bl.che_do_thu_7 === 'CA_NGAY'
        ? bl.che_do_thu_7
        : 'NUA_NGAY';
    const holidays = Array.isArray(bl.ngay_nghi_le)
      ? bl.ngay_nghi_le
          .filter((d): d is string => typeof d === 'string' && d.trim().length > 0)
          .map((d) => str(d.trim(), 16))
          .slice(0, 40)
      : [];

    const rawChamCong =
      bl.cham_cong && typeof bl.cham_cong === 'object' && !Array.isArray(bl.cham_cong)
        ? bl.cham_cong
        : {};
    const chamCong: Record<string, string> = {};
    for (const [k, v] of Object.entries(rawChamCong).slice(0, 1200)) {
      const safeKey = str(k, 80).trim();
      if (!safeKey) continue;
      chamCong[safeKey] = str(v, 160);
    }

    const rawOverrides =
      bl.dieu_chinh_thang &&
      typeof bl.dieu_chinh_thang === 'object' &&
      !Array.isArray(bl.dieu_chinh_thang)
        ? bl.dieu_chinh_thang
        : {};
    const dieuChinhThang: Record<string, Record<string, unknown>> = {};
    for (const [k, v] of Object.entries(rawOverrides).slice(0, 1300)) {
      const safeKey = str(k, 80).trim();
      if (!safeKey || !v || typeof v !== 'object' || Array.isArray(v)) continue;
      dieuChinhThang[safeKey] = stripUndefinedDeep(v as Record<string, unknown>);
    }

    const thamSoRaw =
      bl.tham_so && typeof bl.tham_so === 'object' && !Array.isArray(bl.tham_so)
        ? stripUndefinedDeep(bl.tham_so as unknown as Record<string, unknown>)
        : {};

    base.bang_luong = {
      nam: Math.max(2020, Math.min(2100, Math.round(nonNegNum(bl.nam, new Date().getFullYear())))),
      tong_chi_phi_muc_tieu: nonNegNum(bl.tong_chi_phi_muc_tieu, 0),
      che_do_muc_tieu: cheDoMucTieu,
      co_thang_13: Boolean(bl.co_thang_13),
      he_so_thang_13: nonNegNum(bl.he_so_thang_13, 1),
      che_do_thu_7: cheDoThu7,
      ngay_nghi_le: holidays,
      tham_so: Object.fromEntries(Object.entries(thamSoRaw).slice(0, 20)),
      nhan_su: sanitizeMapList(bl.nhan_su, 100),
      cham_cong: chamCong,
      dieu_chinh_thang: dieuChinhThang,
      nguoi_lap_bieu: str(bl.nguoi_lap_bieu, 150),
      ngay_lap: str(bl.ngay_lap, 30),
    };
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
      // Handle concurrent profile creation across browser tabs cleanly
      if (getFirebaseErrorCode(error) === 'permission-denied') {
        try {
          const check = await getDocFromServer(userRef);
          if (check.exists()) {
            await updateDoc(userRef, {
              ...profileFields,
              updatedAt: serverTimestamp(),
            });
            return;
          }
        } catch {
          // Fall through to structured error reporting below
        }
      }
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
        bang_luong: data.bang_luong,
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
 * Serialized per dossier ID to eliminate concurrent create/update race conditions.
 */
export function saveCloudDossier(
  uid: string,
  hoso: HoSoKhachHang,
  knownCloudIds?: Set<string>
): Promise<string> {
  const safeId = sanitizeFirestoreId(hoso.id);
  const lockKey = `${uid}/${safeId}`;

  return runSerializedByKey(lockKey, async () => {
    const docPath = `users/${uid}/dossiers/${safeId}`;
    const docRef = doc(db, 'users', uid, 'dossiers', safeId);
    const mutableFields = sanitizeDossierFields(hoso);

    const ensureParentProfileIfMissing = async (): Promise<boolean> => {
      const currentUser = auth.currentUser;
      if (!currentUser || currentUser.uid !== uid) return false;
      try {
        const userSnap = await getDocFromServer(doc(db, 'users', uid));
        if (!userSnap.exists()) {
          await ensureUserProfile(currentUser);
          return true;
        }
      } catch {
        // Ignore and let caller report original error
      }
      return false;
    };

    const nowIso = new Date().toISOString();
    const buildCreatePayload = () => ({
      id: safeId,
      ownerId: uid,
      ngay_tao: str(hoso.ngay_tao || nowIso, 40) || nowIso,
      ...mutableFields,
      createdAt: serverTimestamp(),
      updatedAt: serverTimestamp(),
    });

    let docExists = knownCloudIds?.has(safeId) ?? false;
    if (!docExists) {
      try {
        const snap = await getDoc(docRef);
        docExists = snap.exists();
        if (docExists) {
          knownCloudIds?.add(safeId);
        }
      } catch (error) {
        if (getFirebaseErrorCode(error) === 'permission-denied') {
          const createdProfile = await ensureParentProfileIfMissing();
          if (createdProfile) {
            try {
              const retrySnap = await getDocFromServer(docRef);
              docExists = retrySnap.exists();
              if (docExists) knownCloudIds?.add(safeId);
            } catch (retryErr) {
              handleFirestoreError(retryErr, OperationType.GET, docPath);
            }
          } else {
            handleFirestoreError(error, OperationType.GET, docPath);
          }
        } else {
          handleFirestoreError(error, OperationType.GET, docPath);
        }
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
        const code = getFirebaseErrorCode(error);
        if (code === 'not-found') {
          knownCloudIds?.delete(safeId);
          // Fall through to create if deleted concurrently on another device
        } else if (code === 'permission-denied') {
          // Recovery A: Parent profile /users/{uid} missing
          if (await ensureParentProfileIfMissing()) {
            try {
              await updateDoc(docRef, {
                ...mutableFields,
                updatedAt: serverTimestamp(),
              });
              knownCloudIds?.add(safeId);
              return safeId;
            } catch {
              // Continue to Recovery B/C
            }
          }

          // Recovery B/C: Check live server document — missing -> create; legacy schema -> recreate cleanly
          try {
            const latestSnap = await getDocFromServer(docRef);
            if (!latestSnap.exists()) {
              knownCloudIds?.delete(safeId);
              // Fall through to setDoc create below
            } else {
              // Legacy Cloud doc (e.g., older schema or missing createdAt) failed strict update validation;
              // recreate with clean schema preserving original ngay_tao when valid.
              const legacyData = latestSnap.data();
              const preservedNgayTao =
                typeof legacyData?.ngay_tao === 'string' && legacyData.ngay_tao.length > 0
                  ? str(legacyData.ngay_tao, 40)
                  : str(hoso.ngay_tao || nowIso, 40) || nowIso;
              await deleteDoc(docRef);
              await setDoc(docRef, {
                ...buildCreatePayload(),
                ngay_tao: preservedNgayTao,
              });
              knownCloudIds?.add(safeId);
              return safeId;
            }
          } catch {
            handleFirestoreError(error, OperationType.UPDATE, docPath);
          }
        } else {
          handleFirestoreError(error, OperationType.UPDATE, docPath);
        }
      }
    }

    const createPayload = buildCreatePayload();

    try {
      await setDoc(docRef, createPayload);
      knownCloudIds?.add(safeId);
      return safeId;
    } catch (error) {
      if (getFirebaseErrorCode(error) === 'permission-denied') {
        // Recovery 1: Ensure Master Gate parent /users/{uid} exists
        if (await ensureParentProfileIfMissing()) {
          try {
            await setDoc(docRef, createPayload);
            knownCloudIds?.add(safeId);
            return safeId;
          } catch {
            // Proceed to Recovery 2
          }
        }

        // Recovery 2: Document already existed on server (concurrent create or legacy doc), so setDoc hit allow update
        try {
          const latestSnap = await getDocFromServer(docRef);
          if (latestSnap.exists()) {
            try {
              await updateDoc(docRef, {
                ...mutableFields,
                updatedAt: serverTimestamp(),
              });
              knownCloudIds?.add(safeId);
              return safeId;
            } catch {
              const legacyData = latestSnap.data();
              const preservedNgayTao =
                typeof legacyData?.ngay_tao === 'string' && legacyData.ngay_tao.length > 0
                  ? str(legacyData.ngay_tao, 40)
                  : createPayload.ngay_tao;
              await deleteDoc(docRef);
              await setDoc(docRef, {
                ...buildCreatePayload(),
                ngay_tao: preservedNgayTao,
              });
              knownCloudIds?.add(safeId);
              return safeId;
            }
          }
        } catch {
          // Fall through to structured error reporting
        }
      }
      handleFirestoreError(error, OperationType.CREATE, docPath);
    }
  });
}

/**
 * Deletes a user-owned dossier document from Firestore.
 */
export function deleteCloudDossier(
  uid: string,
  dossierId: string,
  knownCloudIds?: Set<string>
): Promise<void> {
  const safeId = sanitizeFirestoreId(dossierId);
  const lockKey = `${uid}/${safeId}`;

  return runSerializedByKey(lockKey, async () => {
    const docPath = `users/${uid}/dossiers/${safeId}`;
    const docRef = doc(db, 'users', uid, 'dossiers', safeId);
    try {
      await deleteDoc(docRef);
      knownCloudIds?.delete(safeId);
    } catch (error) {
      handleFirestoreError(error, OperationType.DELETE, docPath);
    }
  });
}

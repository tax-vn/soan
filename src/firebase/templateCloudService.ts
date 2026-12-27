import type { User } from 'firebase/auth';
import {
  collection,
  deleteDoc,
  doc,
  getDocs,
  limit,
  query,
  serverTimestamp,
  setDoc,
  updateDoc,
  where,
} from 'firebase/firestore';
import type {
  BieuMauWord,
  LoaiHinhDoanhNghiep,
  LoaiHoSo,
  NhomBieuMau,
  SubAccountPermission,
  TheLoaiHoSo,
} from '../types/dossier';
import { getTheLoaiCuaBieuMau } from '../utils/vietnamese';
import { db, handleFirestoreError, OperationType } from './config';
import { sanitizeFirestoreId } from './dossierService';

// Max ~3.3 MB raw .docx file (~4.4 MB base64, split into <= 15 chunks of <= 400k base64 chars)
const MAX_DOCX_BYTES = 3_300_000;
const BASE64_CHUNK_CHARS = 380_000;
const MAX_CHUNKS = 15;

const ALLOWED_THE_LOAI = new Set<TheLoaiHoSo>([
  'SO_TAI_CHINH',
  'BAO_HIEM_XA_HOI',
  'CO_QUAN_THUE',
]);

const ALLOWED_LOAI_HINH = new Set<LoaiHinhDoanhNghiep>([
  'DNTN',
  'TNHH_1TV',
  'TNHH_2TV',
  'CO_PHAN',
  'HOP_DANH',
]);

function arrayBufferToBase64(buffer: ArrayBuffer): string {
  const bytes = new Uint8Array(buffer);
  const chunkSize = 0x8000;
  let binary = '';
  for (let i = 0; i < bytes.length; i += chunkSize) {
    const slice = bytes.subarray(i, i + chunkSize);
    binary += String.fromCharCode(...slice);
  }
  return btoa(binary);
}

function base64ToArrayBuffer(base64: string): ArrayBuffer {
  const binary = atob(base64);
  const len = binary.length;
  const bytes = new Uint8Array(len);
  for (let i = 0; i < len; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  return bytes.buffer;
}

function splitBase64IntoChunks(base64: string): string[] {
  const chunks: string[] = [];
  for (let i = 0; i < base64.length; i += BASE64_CHUNK_CHARS) {
    chunks.push(base64.slice(i, i + BASE64_CHUNK_CHARS));
  }
  return chunks;
}

function str(val: unknown, maxLen: number, fallback = ''): string {
  const s = typeof val === 'string' ? val : fallback;
  return s.length > maxLen ? s.slice(0, maxLen) : s;
}

function sanitizeTemplateMetaFields(tpl: BieuMauWord, chunkCount: number) {
  const theLoai = getTheLoaiCuaBieuMau(tpl);
  const safeTheLoai: TheLoaiHoSo = ALLOWED_THE_LOAI.has(theLoai) ? theLoai : 'SO_TAI_CHINH';

  const apDungLoaiHinh = Array.from(
    new Set((tpl.ap_dung_loai_hinh || []).filter((lh) => ALLOWED_LOAI_HINH.has(lh)))
  ).slice(0, 10);

  const apDungNghiepVu = Array.from(
    new Set((tpl.ap_dung_nghiep_vu || []).map((v) => String(v).trim()).filter(Boolean))
  ).slice(0, 30);

  const truongPhatHien = Array.from(
    new Set((tpl.truong_phat_hien || []).map((t) => str(t, 120)).filter(Boolean))
  ).slice(0, 300);

  const vongLapPhatHien = Array.from(
    new Set((tpl.vong_lap_phat_hien || []).map((t) => str(t, 120)).filter(Boolean))
  ).slice(0, 100);

  const nowIso = new Date().toISOString();
  const kichThuoc = Math.max(1, Math.min(4_000_000, Math.round(tpl.kich_thuoc_bytes || tpl.file_data.byteLength || 1)));

  return {
    ten_bieu_mau: str(tpl.ten_bieu_mau?.trim(), 300) || 'Biểu mẫu Word',
    the_loai: safeTheLoai,
    nhom: str(tpl.nhom, 60, 'KHAC') || 'KHAC',
    hau_to_file: str(tpl.hau_to_file?.trim(), 80, 'BieuMau') || 'BieuMau',
    ap_dung_loai_hinh: apDungLoaiHinh,
    ap_dung_nghiep_vu: apDungNghiepVu,
    can_cu_phap_ly: str(tpl.can_cu_phap_ly, 300),
    phien_ban: str(tpl.phien_ban?.trim(), 40, 'v1.0') || 'v1.0',
    ngay_ap_dung: str(tpl.ngay_ap_dung, 30),
    trang_thai: tpl.trang_thai === 'HET_HIEU_LUC' ? ('HET_HIEU_LUC' as const) : ('HIEU_LUC' as const),
    ten_file_goc: str(tpl.ten_file_goc?.trim(), 255, 'bieu_mau.docx') || 'bieu_mau.docx',
    kich_thuoc_bytes: kichThuoc,
    chunk_count: Math.max(1, Math.min(MAX_CHUNKS, chunkCount)),
    ngay_tai_len: str(tpl.ngay_tai_len || nowIso, 40) || nowIso,
    truong_phat_hien: truongPhatHien,
    vong_lap_phat_hien: vongLapPhatHien,
  };
}

/**
 * Super Admin only: Uploads a new Word template (.docx) to Cloud Firestore.
 * Parent metadata document is created first, followed by write-once binary chunks.
 */
export async function uploadCloudTemplate(user: User, tpl: BieuMauWord): Promise<BieuMauWord> {
  const byteLen = tpl.file_data?.byteLength || 0;
  if (byteLen <= 0) {
    throw new Error('File biểu mẫu .docx rỗng, không thể tải lên Cloud.');
  }
  if (byteLen > MAX_DOCX_BYTES) {
    throw new Error(
      `File biểu mẫu vượt quá giới hạn lưu trữ Cloud (${(MAX_DOCX_BYTES / 1_000_000).toFixed(1)} MB). Vui lòng nén ảnh bên trong file Word rồi thử lại.`
    );
  }

  const base64 = arrayBufferToBase64(tpl.file_data);
  const chunks = splitBase64IntoChunks(base64);
  if (chunks.length === 0 || chunks.length > MAX_CHUNKS) {
    throw new Error('File biểu mẫu quá lớn để chia gói lưu lên Cloud Firestore.');
  }

  const safeId = sanitizeFirestoreId(tpl.id, 'tpl');
  const uploadedByEmail = (user.email || '').trim().toLowerCase();
  const meta = sanitizeTemplateMetaFields(tpl, chunks.length);

  const parentPath = `cloud_templates/${safeId}`;
  const parentRef = doc(db, 'cloud_templates', safeId);

  // Step 1: Write parent metadata doc FIRST (required by Master Gate on /chunks)
  try {
    await setDoc(parentRef, {
      id: safeId,
      ...meta,
      uploadedBy: user.uid,
      uploadedByEmail,
      createdAt: serverTimestamp(),
      updatedAt: serverTimestamp(),
    });
  } catch (error) {
    handleFirestoreError(error, OperationType.CREATE, parentPath);
  }

  // Step 2: Write immutable binary chunks sequentially to stay gentle on burst limits
  for (let i = 0; i < chunks.length; i++) {
    const chunkId = `chunk_${i}`;
    const chunkPath = `cloud_templates/${safeId}/chunks/${chunkId}`;
    try {
      await setDoc(doc(db, 'cloud_templates', safeId, 'chunks', chunkId), {
        templateId: safeId,
        index: i,
        data: chunks[i],
        createdAt: serverTimestamp(),
      });
    } catch (error) {
      // Roll back partial upload cleanly
      await deleteCloudTemplate(safeId).catch(() => {});
      handleFirestoreError(error, OperationType.CREATE, chunkPath);
    }
  }

  return {
    ...tpl,
    id: safeId,
    the_loai: meta.the_loai,
    nhom: meta.nhom as NhomBieuMau,
    hau_to_file: meta.hau_to_file,
    ap_dung_loai_hinh: meta.ap_dung_loai_hinh,
    ap_dung_nghiep_vu: meta.ap_dung_nghiep_vu as LoaiHoSo[],
    can_cu_phap_ly: meta.can_cu_phap_ly,
    phien_ban: meta.phien_ban,
    ngay_ap_dung: meta.ngay_ap_dung,
    trang_thai: meta.trang_thai,
    ten_file_goc: meta.ten_file_goc,
    kich_thuoc_bytes: meta.kich_thuoc_bytes,
    chunk_count: meta.chunk_count,
    ngay_tai_len: meta.ngay_tai_len,
    truong_phat_hien: meta.truong_phat_hien,
    vong_lap_phat_hien: meta.vong_lap_phat_hien,
    la_mau_mac_dinh: false,
    nguon_luu: 'CLOUD',
    uploaded_by_email: uploadedByEmail,
  };
}

/**
 * Super Admin only: Updates metadata / classification / status of an existing Cloud template
 * without re-uploading binary chunks.
 */
export async function updateCloudTemplateMetadata(tpl: BieuMauWord): Promise<void> {
  const safeId = sanitizeFirestoreId(tpl.id, 'tpl');
  const parentPath = `cloud_templates/${safeId}`;
  const chunkCount = tpl.chunk_count && tpl.chunk_count >= 1 ? tpl.chunk_count : 1;
  const meta = sanitizeTemplateMetaFields(tpl, chunkCount);

  try {
    await updateDoc(doc(db, 'cloud_templates', safeId), {
      ...meta,
      updatedAt: serverTimestamp(),
    });
  } catch (error) {
    handleFirestoreError(error, OperationType.UPDATE, parentPath);
  }
}

/**
 * Super Admin only: Deletes binary chunks first, then deletes the Cloud template metadata doc.
 */
export async function deleteCloudTemplate(templateId: string): Promise<void> {
  const safeId = sanitizeFirestoreId(templateId, 'tpl');
  const chunksColPath = `cloud_templates/${safeId}/chunks`;

  try {
    const q = query(
      collection(db, 'cloud_templates', safeId, 'chunks'),
      where('templateId', '==', safeId),
      limit(20)
    );
    const snap = await getDocs(q);
    for (const chunkDoc of snap.docs) {
      try {
        await deleteDoc(chunkDoc.ref);
      } catch (err) {
        handleFirestoreError(err, OperationType.DELETE, `${chunksColPath}/${chunkDoc.id}`);
      }
    }
  } catch (error) {
    // If parent was already partially missing or no chunks exist, still attempt deleting parent
    const code =
      typeof error === 'object' && error !== null && 'code' in error
        ? String((error as { code?: unknown }).code)
        : '';
    if (code === 'permission-denied') {
      handleFirestoreError(error, OperationType.LIST, chunksColPath);
    }
  }

  const parentPath = `cloud_templates/${safeId}`;
  try {
    await deleteDoc(doc(db, 'cloud_templates', safeId));
  } catch (error) {
    handleFirestoreError(error, OperationType.DELETE, parentPath);
  }
}

async function downloadTemplateBinaryFromCloud(templateId: string): Promise<ArrayBuffer> {
  const chunksColPath = `cloud_templates/${templateId}/chunks`;
  try {
    const q = query(
      collection(db, 'cloud_templates', templateId, 'chunks'),
      where('templateId', '==', templateId),
      limit(20)
    );
    const snap = await getDocs(q);
    const sortedChunks = snap.docs
      .map((d) => {
        const data = d.data();
        return {
          index: typeof data.index === 'number' ? data.index : 0,
          data: typeof data.data === 'string' ? data.data : '',
        };
      })
      .sort((a, b) => a.index - b.index);

    const combinedBase64 = sortedChunks.map((c) => c.data).join('');
    if (!combinedBase64) {
      throw new Error(`Không tìm thấy dữ liệu file Word trên Cloud cho biểu mẫu ${templateId}.`);
    }
    return base64ToArrayBuffer(combinedBase64);
  } catch (error) {
    handleFirestoreError(error, OperationType.LIST, chunksColPath);
  }
}

interface CloudTemplateMetaRow {
  id: string;
  ten_bieu_mau: string;
  the_loai: TheLoaiHoSo;
  nhom: NhomBieuMau;
  hau_to_file: string;
  ap_dung_loai_hinh: LoaiHinhDoanhNghiep[];
  ap_dung_nghiep_vu: LoaiHoSo[];
  can_cu_phap_ly: string;
  phien_ban: string;
  ngay_ap_dung: string;
  trang_thai: 'HIEU_LUC' | 'HET_HIEU_LUC';
  ten_file_goc: string;
  kich_thuoc_bytes: number;
  chunk_count: number;
  ngay_tai_len: string;
  truong_phat_hien: string[];
  vong_lap_phat_hien: string[];
  uploaded_by_email: string;
}

function parseMetaRow(docId: string, data: Record<string, unknown>): CloudTemplateMetaRow {
  const rawTheLoai = typeof data.the_loai === 'string' ? (data.the_loai as TheLoaiHoSo) : 'SO_TAI_CHINH';
  const theLoai: TheLoaiHoSo = ALLOWED_THE_LOAI.has(rawTheLoai) ? rawTheLoai : 'SO_TAI_CHINH';

  return {
    id: typeof data.id === 'string' ? data.id : docId,
    ten_bieu_mau: typeof data.ten_bieu_mau === 'string' ? data.ten_bieu_mau : 'Biểu mẫu Word',
    the_loai: theLoai,
    nhom: (typeof data.nhom === 'string' ? data.nhom : 'KHAC') as NhomBieuMau,
    hau_to_file: typeof data.hau_to_file === 'string' ? data.hau_to_file : 'BieuMau',
    ap_dung_loai_hinh: Array.isArray(data.ap_dung_loai_hinh)
      ? (data.ap_dung_loai_hinh as LoaiHinhDoanhNghiep[])
      : [],
    ap_dung_nghiep_vu: Array.isArray(data.ap_dung_nghiep_vu)
      ? (data.ap_dung_nghiep_vu as LoaiHoSo[])
      : [],
    can_cu_phap_ly: typeof data.can_cu_phap_ly === 'string' ? data.can_cu_phap_ly : '',
    phien_ban: typeof data.phien_ban === 'string' ? data.phien_ban : 'v1.0',
    ngay_ap_dung: typeof data.ngay_ap_dung === 'string' ? data.ngay_ap_dung : '',
    trang_thai: data.trang_thai === 'HET_HIEU_LUC' ? 'HET_HIEU_LUC' : 'HIEU_LUC',
    ten_file_goc: typeof data.ten_file_goc === 'string' ? data.ten_file_goc : 'bieu_mau.docx',
    kich_thuoc_bytes: typeof data.kich_thuoc_bytes === 'number' ? data.kich_thuoc_bytes : 0,
    chunk_count: typeof data.chunk_count === 'number' ? data.chunk_count : 1,
    ngay_tai_len: typeof data.ngay_tai_len === 'string' ? data.ngay_tai_len : new Date().toISOString(),
    truong_phat_hien: Array.isArray(data.truong_phat_hien)
      ? data.truong_phat_hien.map(String)
      : [],
    vong_lap_phat_hien: Array.isArray(data.vong_lap_phat_hien)
      ? data.vong_lap_phat_hien.map(String)
      : [],
    uploaded_by_email: typeof data.uploadedByEmail === 'string' ? data.uploadedByEmail : '',
  };
}

/**
 * Fetches Cloud templates the current user is authorized to use.
 * - Super Admin: loads all Cloud templates (HIEU_LUC & HET_HIEU_LUC).
 * - Active Sub-Account: loads only HIEU_LUC templates inside allowedCategories,
 *   further filtered by allowedTemplateIds if allowAllInCategories is false.
 * - Reuses cached binary ArrayBuffer from IndexedDB when id/ngay_tai_len/kich_thuoc_bytes match
 *   to keep Firestore read quota minimal.
 */
export async function fetchAuthorizedCloudTemplates(options: {
  isSuperAdmin: boolean;
  permission: SubAccountPermission | null;
  cachedTemplates: BieuMauWord[];
}): Promise<BieuMauWord[]> {
  const { isSuperAdmin, permission, cachedTemplates } = options;

  let metaRows: CloudTemplateMetaRow[] = [];

  if (isSuperAdmin) {
    try {
      const q = query(collection(db, 'cloud_templates'), limit(200));
      const snap = await getDocs(q);
      metaRows = snap.docs.map((d) => parseMetaRow(d.id, d.data() as Record<string, unknown>));
    } catch (error) {
      handleFirestoreError(error, OperationType.LIST, 'cloud_templates');
    }
  } else if (permission && permission.status === 'ACTIVE' && permission.allowedCategories.length > 0) {
    // Query one allowed category at a time so Firestore security rules statically prove compliance
    const seen = new Map<string, CloudTemplateMetaRow>();
    for (const category of permission.allowedCategories) {
      try {
        const q = query(
          collection(db, 'cloud_templates'),
          where('trang_thai', '==', 'HIEU_LUC'),
          where('the_loai', '==', category),
          limit(100)
        );
        const snap = await getDocs(q);
        for (const d of snap.docs) {
          const row = parseMetaRow(d.id, d.data() as Record<string, unknown>);
          if (
            permission.allowAllInCategories ||
            permission.allowedTemplateIds.includes(row.id)
          ) {
            seen.set(row.id, row);
          }
        }
      } catch (error) {
        handleFirestoreError(error, OperationType.LIST, 'cloud_templates');
      }
    }
    metaRows = Array.from(seen.values());
  } else {
    return [];
  }

  const cacheById = new Map<string, BieuMauWord>();
  for (const t of cachedTemplates) {
    cacheById.set(t.id, t);
  }

  const hydrated: BieuMauWord[] = [];
  for (const row of metaRows) {
    const cached = cacheById.get(row.id);
    const cacheValid =
      cached &&
      cached.file_data &&
      cached.file_data.byteLength > 0 &&
      cached.ngay_tai_len === row.ngay_tai_len &&
      cached.kich_thuoc_bytes === row.kich_thuoc_bytes;

    let fileData: ArrayBuffer;
    if (cacheValid) {
      fileData = cached.file_data;
    } else {
      fileData = await downloadTemplateBinaryFromCloud(row.id);
    }

    hydrated.push({
      id: row.id,
      ten_bieu_mau: row.ten_bieu_mau,
      the_loai: row.the_loai,
      nhom: row.nhom,
      hau_to_file: row.hau_to_file,
      ap_dung_loai_hinh: row.ap_dung_loai_hinh,
      ap_dung_nghiep_vu: row.ap_dung_nghiep_vu,
      can_cu_phap_ly: row.can_cu_phap_ly,
      phien_ban: row.phien_ban,
      ngay_ap_dung: row.ngay_ap_dung,
      trang_thai: row.trang_thai,
      la_mau_mac_dinh: false,
      nguon_luu: 'CLOUD',
      uploaded_by_email: row.uploaded_by_email,
      chunk_count: row.chunk_count,
      ten_file_goc: row.ten_file_goc,
      kich_thuoc_bytes: row.kich_thuoc_bytes,
      ngay_tai_len: row.ngay_tai_len,
      truong_phat_hien: row.truong_phat_hien,
      vong_lap_phat_hien: row.vong_lap_phat_hien,
      file_data: fileData,
    });
  }

  return hydrated.sort((a, b) => b.ngay_tai_len.localeCompare(a.ngay_tai_len));
}

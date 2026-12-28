import React, { useMemo, useRef, useState } from 'react';
import {
  Archive,
  CheckCircle2,
  Cloud,
  Download,
  FileUp,
  Lock,
  LogIn,
  RefreshCw,
  ShieldCheck,
  SlidersHorizontal,
  Trash2,
} from 'lucide-react';
import {
  SUPER_ADMIN_EMAIL,
  type BieuMauWord,
  type LoaiHinhDoanhNghiep,
  type LoaiHoSo,
  type NhomBieuMau,
  type SubAccountPermission,
  type TheLoaiHoSo,
} from '../types/dossier';
import { inspectDocxTemplate, triggerBlobDownload } from '../utils/docxEngine';
import {
  buildDanhSachCshHuongLoiDocxBuffer,
  createDanhSachCshHuongLoiTemplate,
  MAU_68_CSH_TEMPLATE_ID,
} from '../utils/beneficialOwnerDocxBuilder';
import {
  buildMau6DanhSachThanhVienDocxBuffer,
  createMau6DanhSachThanhVienTemplate,
  MAU_6_TV_TNHH2TV_TEMPLATE_ID,
} from '../utils/memberListDocxBuilder';
import {
  buildDieuLeTnhh2tvDocxBuffer,
  createDieuLeTnhh2tvTemplate,
  DIEU_LE_TNHH_2TV_TEMPLATE_ID,
} from '../utils/charterTnhh2tvDocxBuilder';
import {
  buildDieuLeTnhh1tvDocxBuffer,
  createDieuLeTnhh1tvTemplate,
  DIEU_LE_TNHH_1TV_TEMPLATE_ID,
} from '../utils/charterTnhh1tvDocxBuilder';
import {
  buildDieuLeCtcpDocxBuffer,
  createDieuLeCtcpTemplate,
  DIEU_LE_CTCP_TEMPLATE_ID,
} from '../utils/charterCtcpDocxBuilder';
import {
  buildMau1DangKyDntnDocxBuffer,
  createMau1DangKyDntnTemplate,
  MAU_1_DNTN_TEMPLATE_ID,
} from '../utils/dntnRegistrationDocxBuilder';
import {
  buildMau2DangKyTnhh1tvDocxBuffer,
  createMau2DangKyTnhh1tvTemplate,
  MAU_2_TNHH_1TV_TEMPLATE_ID,
} from '../utils/tnhh1tvRegistrationDocxBuilder';
import {
  DANH_SACH_THE_LOAI,
  formatVietnameseDateShort,
  getTheLoaiCuaBieuMau,
  LOAI_HO_SO_THEO_THE_LOAI,
  MO_TA_THE_LOAI_HO_SO,
  sanitizeFilePrefix,
  TEN_LOAI_HINH,
  TEN_LOAI_HO_SO,
  TEN_NHOM_BIEU_MAU,
  TEN_THE_LOAI_HO_SO,
} from '../utils/vietnamese';

interface TemplateManagerProps {
  templates: BieuMauWord[];
  isSignedIn: boolean;
  isSuperAdmin: boolean;
  subAccountPermission: SubAccountPermission | null;
  cloudLoading: boolean;
  onSignIn: () => Promise<void>;
  onRefreshCloud: () => Promise<void>;
  onSaveTemplate: (tpl: BieuMauWord) => Promise<void>;
  onDeleteTemplate: (id: string) => Promise<void>;
  onClearAllTemplates: () => Promise<void>;
}

const inputCls =
  'w-full rounded-md border border-slate-300 bg-white px-3 py-2 text-sm text-slate-900 placeholder:text-slate-400 focus:border-[#1E3A5F] focus:outline-none focus:ring-2 focus:ring-[#1E3A5F]/15';

type TheLoaiFilter = 'ALL' | TheLoaiHoSo;
type NghiepVuFilter = 'ALL' | 'DUNG_CHUNG' | LoaiHoSo;
type LoaiHinhFilter = 'ALL' | LoaiHinhDoanhNghiep;

const DEFAULT_LEGAL_REF: Record<TheLoaiHoSo, string> = {
  SO_TAI_CHINH: 'Nghị định 168/2025/NĐ-CP & Thông tư 68/2025/TT-BTC',
  BAO_HIEM_XA_HOI: 'Quyết định BHXH Việt Nam / Bộ luật Lao động',
  CO_QUAN_THUE: 'Luật Quản lý thuế & Thông tư hướng dẫn',
};

export const TemplateManager: React.FC<TemplateManagerProps> = ({
  templates,
  isSignedIn,
  isSuperAdmin,
  subAccountPermission,
  cloudLoading,
  onSignIn,
  onRefreshCloud,
  onSaveTemplate,
  onDeleteTemplate,
  onClearAllTemplates,
}) => {
  const [filterTheLoai, setFilterTheLoai] = useState<TheLoaiFilter>('ALL');
  const [filterStatus, setFilterStatus] = useState<'ALL' | 'HIEU_LUC' | 'HET_HIEU_LUC'>('HIEU_LUC');
  const [filterNghiepVu, setFilterNghiepVu] = useState<NghiepVuFilter>('ALL');
  const [filterLoaiHinh, setFilterLoaiHinh] = useState<LoaiHinhFilter>('ALL');
  const [uploadError, setUploadError] = useState<string | null>(null);
  const [uploadSuccess, setUploadSuccess] = useState<string | null>(null);
  const [busyAction, setBusyAction] = useState(false);

  // Xác nhận xóa trực tiếp (không dùng window.confirm)
  const [confirmDeleteId, setConfirmDeleteId] = useState<string | null>(null);
  const [confirmClearAll, setConfirmClearAll] = useState(false);

  // Chỉnh sửa phân loại trực tiếp cho biểu mẫu đã lưu (chỉ Super Admin)
  const [editingId, setEditingId] = useState<string | null>(null);
  const [editTen, setEditTen] = useState('');
  const [editTheLoai, setEditTheLoai] = useState<TheLoaiHoSo>('SO_TAI_CHINH');
  const [editNhom, setEditNhom] = useState<NhomBieuMau>('KHAC');
  const [editCanCu, setEditCanCu] = useState('');
  const [editPhienBan, setEditPhienBan] = useState('v1.0');
  const [editNghiepVu, setEditNghiepVu] = useState<LoaiHoSo[]>([]);
  const [editLoaiHinh, setEditLoaiHinh] = useState<LoaiHinhDoanhNghiep[]>([]);

  // Form tải lên mẫu Word mới (chỉ Super Admin)
  const [pendingFile, setPendingFile] = useState<{
    name: string;
    buffer: ArrayBuffer;
    fields: string[];
    loops: string[];
    customFields: string[];
  } | null>(null);
  const [tenBieuMau, setTenBieuMau] = useState('');
  const [theLoai, setTheLoai] = useState<TheLoaiHoSo>('SO_TAI_CHINH');
  const [nhom, setNhom] = useState<NhomBieuMau>('GIAY_DE_NGHI');
  const [hauToFile, setHauToFile] = useState('GiayDeNghi');
  const [canCuPhapLy, setCanCuPhapLy] = useState(DEFAULT_LEGAL_REF.SO_TAI_CHINH);
  const [phienBan, setPhienBan] = useState('v1.0');
  const [ngayApDung, setNgayApDung] = useState(new Date().toISOString().slice(0, 10));
  const [apDungLoaiHinh, setApDungLoaiHinh] = useState<LoaiHinhDoanhNghiep[]>([]);
  const [apDungNghiepVu, setApDungNghiepVu] = useState<LoaiHoSo[]>([]);

  const fileInputRef = useRef<HTMLInputElement>(null);

  const isActiveSubAccount =
    !isSuperAdmin && subAccountPermission !== null && subAccountPermission.status === 'ACTIVE';
  const isSuspendedSubAccount =
    !isSuperAdmin && subAccountPermission !== null && subAccountPermission.status === 'SUSPENDED';

  const countByCategory = useMemo(() => {
    const counts: Record<TheLoaiHoSo, number> = {
      SO_TAI_CHINH: 0,
      BAO_HIEM_XA_HOI: 0,
      CO_QUAN_THUE: 0,
    };
    for (const tpl of templates) {
      if (filterStatus !== 'ALL' && tpl.trang_thai !== filterStatus) continue;
      counts[getTheLoaiCuaBieuMau(tpl)] += 1;
    }
    return counts;
  }, [templates, filterStatus]);

  const totalMatchingStatus = useMemo(
    () =>
      templates.filter((t) => filterStatus === 'ALL' || t.trang_thai === filterStatus).length,
    [templates, filterStatus]
  );

  const filteredTemplates = useMemo(() => {
    const matched = templates.filter((t) => {
      if (filterStatus !== 'ALL' && t.trang_thai !== filterStatus) return false;
      const cat = getTheLoaiCuaBieuMau(t);
      if (filterTheLoai !== 'ALL' && cat !== filterTheLoai) return false;

      const nv = t.ap_dung_nghiep_vu || [];
      if (filterNghiepVu === 'DUNG_CHUNG') {
        if (nv.length !== 0) return false;
      } else if (filterNghiepVu !== 'ALL') {
        if (!(nv.length === 0 || nv.includes(filterNghiepVu))) return false;
      }
      if (filterLoaiHinh !== 'ALL') {
        if (t.ap_dung_loai_hinh.length > 0 && !t.ap_dung_loai_hinh.includes(filterLoaiHinh)) {
          return false;
        }
      }
      return true;
    });

    return matched.sort((a, b) => {
      const keyA = `${getTheLoaiCuaBieuMau(a)}_${a.hau_to_file}_${a.ten_bieu_mau}`;
      const keyB = `${getTheLoaiCuaBieuMau(b)}_${b.hau_to_file}_${b.ten_bieu_mau}`;
      return keyA.localeCompare(keyB, 'vi', { numeric: true });
    });
  }, [templates, filterTheLoai, filterStatus, filterNghiepVu, filterLoaiHinh]);

  const handleFilePick = async (file: File) => {
    setUploadError(null);
    setUploadSuccess(null);
    if (!file.name.toLowerCase().endsWith('.docx')) {
      setUploadError('Chỉ hỗ trợ định dạng Microsoft Word .docx (không hỗ trợ .doc cũ).');
      return;
    }
    if (file.size > 3_300_000) {
      setUploadError(
        'File biểu mẫu vượt quá giới hạn 3,3 MB của kho Cloud. Vui lòng nén ảnh bên trong file Word rồi thử lại.'
      );
      return;
    }
    try {
      const buffer = await file.arrayBuffer();
      const inspected = inspectDocxTemplate(buffer);
      setPendingFile({
        name: file.name,
        buffer,
        fields: inspected.truong_phat_hien,
        loops: inspected.vong_lap_phat_hien,
        customFields: inspected.truong_tuy_bien,
      });
      const baseName = file.name.replace(/\.docx$/i, '');
      setTenBieuMau(baseName);
      setHauToFile(sanitizeFilePrefix(baseName));
      const initialCat: TheLoaiHoSo =
        filterTheLoai === 'ALL' ? 'SO_TAI_CHINH' : filterTheLoai;
      setTheLoai(initialCat);
      setCanCuPhapLy(DEFAULT_LEGAL_REF[initialCat]);
      setApDungNghiepVu([]);
    } catch (err) {
      setUploadError(
        `Không thể đọc cấu trúc file Word: ${err instanceof Error ? err.message : 'File bị lỗi hoặc có mật khẩu'}`
      );
    }
  };

  const handleChangeUploadCategory = (nextCat: TheLoaiHoSo) => {
    const prevDefault = DEFAULT_LEGAL_REF[theLoai];
    setTheLoai(nextCat);
    // Giữ lại các nghiệp vụ thuộc thể loại mới
    const validProcs = new Set(LOAI_HO_SO_THEO_THE_LOAI[nextCat]);
    setApDungNghiepVu((prev) => prev.filter((p) => validProcs.has(p)));
    if (!canCuPhapLy.trim() || canCuPhapLy === prevDefault) {
      setCanCuPhapLy(DEFAULT_LEGAL_REF[nextCat]);
    }
    // Gợi ý nhóm biểu mẫu mặc định phù hợp
    if (nextCat === 'BAO_HIEM_XA_HOI') setNhom('TO_KHAI_BHXH');
    else if (nextCat === 'CO_QUAN_THUE') setNhom('QUYET_DINH');
    else setNhom('GIAY_DE_NGHI');
  };

  const handleToggleLoaiHinh = (lh: LoaiHinhDoanhNghiep) => {
    setApDungLoaiHinh((prev) =>
      prev.includes(lh) ? prev.filter((item) => item !== lh) : [...prev, lh]
    );
  };

  const handleToggleNghiepVu = (nv: LoaiHoSo) => {
    setApDungNghiepVu((prev) =>
      prev.includes(nv) ? prev.filter((item) => item !== nv) : [...prev, nv]
    );
  };

  const startEditClassification = (tpl: BieuMauWord) => {
    if (editingId === tpl.id) {
      setEditingId(null);
      return;
    }
    const cat = getTheLoaiCuaBieuMau(tpl);
    setEditingId(tpl.id);
    setEditTen(tpl.ten_bieu_mau);
    setEditTheLoai(cat);
    setEditNhom(tpl.nhom);
    setEditCanCu(tpl.can_cu_phap_ly);
    setEditPhienBan(tpl.phien_ban);
    setEditNghiepVu(tpl.ap_dung_nghiep_vu ? [...tpl.ap_dung_nghiep_vu] : []);
    setEditLoaiHinh([...tpl.ap_dung_loai_hinh]);
  };

  const handleSaveClassification = async (tpl: BieuMauWord) => {
    setUploadError(null);
    setBusyAction(true);
    try {
      await onSaveTemplate({
        ...tpl,
        ten_bieu_mau: editTen.trim() || tpl.ten_bieu_mau,
        the_loai: editTheLoai,
        nhom: editNhom,
        can_cu_phap_ly: editCanCu.trim(),
        phien_ban: editPhienBan.trim() || tpl.phien_ban,
        ap_dung_nghiep_vu: editNghiepVu,
        ap_dung_loai_hinh: editLoaiHinh,
      });
      setEditingId(null);
      setUploadSuccess(`Đã cập nhật thông tin & phân loại Cloud cho mẫu "${editTen.trim() || tpl.ten_bieu_mau}".`);
    } catch (err) {
      setUploadError(
        err instanceof Error ? err.message : 'Không thể cập nhật thông tin biểu mẫu lên Cloud.'
      );
    } finally {
      setBusyAction(false);
    }
  };

  const handleSaveNewTemplate = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!pendingFile) return;
    if (!tenBieuMau.trim()) {
      setUploadError('Vui lòng nhập tên hiển thị của biểu mẫu.');
      return;
    }

    setUploadError(null);
    setBusyAction(true);
    try {
      const newTpl: BieuMauWord = {
        id: `tpl_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
        ten_bieu_mau: tenBieuMau.trim(),
        the_loai: theLoai,
        nhom,
        hau_to_file: sanitizeFilePrefix(hauToFile || tenBieuMau),
        ap_dung_loai_hinh: apDungLoaiHinh,
        ap_dung_nghiep_vu: apDungNghiepVu,
        can_cu_phap_ly: canCuPhapLy.trim() || 'Mẫu chuẩn hệ thống',
        phien_ban: phienBan.trim() || 'v1.0',
        ngay_ap_dung: ngayApDung,
        trang_thai: 'HIEU_LUC',
        la_mau_mac_dinh: false,
        nguon_luu: 'CLOUD',
        ten_file_goc: pendingFile.name,
        kich_thuoc_bytes: pendingFile.buffer.byteLength,
        ngay_tai_len: new Date().toISOString(),
        truong_phat_hien: pendingFile.fields,
        vong_lap_phat_hien: pendingFile.loops,
        file_data: pendingFile.buffer,
      };

      await onSaveTemplate(newTpl);
      setPendingFile(null);
      setTenBieuMau('');
      setApDungLoaiHinh([]);
      setApDungNghiepVu([]);
      setUploadSuccess(
        `Đã lưu lên Cloud mẫu "${newTpl.ten_bieu_mau}" (${TEN_THE_LOAI_HO_SO[theLoai]} · ${newTpl.truong_phat_hien.length} trường, ${newTpl.vong_lap_phat_hien.length} vòng lặp/điều kiện).`
      );
    } catch (err) {
      setUploadError(
        err instanceof Error ? err.message : 'Không thể tải biểu mẫu lên Cloud. Vui lòng thử lại.'
      );
    } finally {
      setBusyAction(false);
    }
  };

  const handleDownloadOriginal = (tpl: BieuMauWord) => {
    const blob = new Blob([tpl.file_data], {
      type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    });
    triggerBlobDownload(blob, tpl.ten_file_goc || `${tpl.hau_to_file}.docx`);
  };

  const handleToggleExpire = async (tpl: BieuMauWord) => {
    setUploadError(null);
    setBusyAction(true);
    try {
      await onSaveTemplate({
        ...tpl,
        trang_thai: tpl.trang_thai === 'HIEU_LUC' ? 'HET_HIEU_LUC' : 'HIEU_LUC',
      });
    } catch (err) {
      setUploadError(
        err instanceof Error ? err.message : 'Không thể đổi trạng thái biểu mẫu trên Cloud.'
      );
    } finally {
      setBusyAction(false);
    }
  };

  const handleConfirmDeleteSingle = async (tpl: BieuMauWord) => {
    setUploadError(null);
    setBusyAction(true);
    try {
      await onDeleteTemplate(tpl.id);
      setConfirmDeleteId(null);
      setUploadSuccess(`Đã xóa biểu mẫu "${tpl.ten_bieu_mau}" khỏi kho Cloud.`);
    } catch (err) {
      setUploadError(
        err instanceof Error ? err.message : 'Không thể xóa biểu mẫu khỏi Cloud.'
      );
    } finally {
      setBusyAction(false);
    }
  };

  const handleConfirmClearAll = async () => {
    setUploadError(null);
    setBusyAction(true);
    try {
      await onClearAllTemplates();
      setConfirmClearAll(false);
      setUploadSuccess('Đã xóa toàn bộ biểu mẫu trong kho Cloud. Bạn có thể nạp lại bộ mẫu chuẩn mới.');
    } catch (err) {
      setUploadError(
        err instanceof Error ? err.message : 'Không thể xóa toàn bộ biểu mẫu lúc này.'
      );
    } finally {
      setBusyAction(false);
    }
  };

  const hasMau68Csh = useMemo(
    () => templates.some((t) => t.id === MAU_68_CSH_TEMPLATE_ID),
    [templates]
  );

  const hasMau6Tv = useMemo(
    () => templates.some((t) => t.id === MAU_6_TV_TNHH2TV_TEMPLATE_ID),
    [templates]
  );

  const hasDieuLe2tv = useMemo(
    () => templates.some((t) => t.id === DIEU_LE_TNHH_2TV_TEMPLATE_ID),
    [templates]
  );

  const hasDieuLe1tv = useMemo(
    () => templates.some((t) => t.id === DIEU_LE_TNHH_1TV_TEMPLATE_ID),
    [templates]
  );

  const hasDieuLeCtcp = useMemo(
    () => templates.some((t) => t.id === DIEU_LE_CTCP_TEMPLATE_ID),
    [templates]
  );

  const hasMau1Dntn = useMemo(
    () => templates.some((t) => t.id === MAU_1_DNTN_TEMPLATE_ID),
    [templates]
  );

  const hasMau2Tnhh1tv = useMemo(
    () => templates.some((t) => t.id === MAU_2_TNHH_1TV_TEMPLATE_ID),
    [templates]
  );

  const handleUploadMau68ToCloud = async () => {
    setUploadError(null);
    setBusyAction(true);
    try {
      const tpl = createDanhSachCshHuongLoiTemplate();
      await onSaveTemplate(tpl);
      setUploadSuccess(
        'Đã lưu "Mẫu số 10 - Danh sách chủ sở hữu hưởng lợi của doanh nghiệp" vào kho Cloud (Hồ sơ Sở Tài chính).'
      );
    } catch (err) {
      setUploadError(
        err instanceof Error ? err.message : 'Không thể lưu Mẫu số 10 lên Cloud lúc này.'
      );
    } finally {
      setBusyAction(false);
    }
  };

  const handleDownloadMau68Docx = () => {
    const buffer = buildDanhSachCshHuongLoiDocxBuffer();
    const blob = new Blob([buffer], {
      type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    });
    triggerBlobDownload(blob, 'Mau_so_10_Danh_sach_CSH_huong_loi.docx');
  };

  const handleUploadMau6ToCloud = async () => {
    setUploadError(null);
    setBusyAction(true);
    try {
      const tpl = createMau6DanhSachThanhVienTemplate();
      await onSaveTemplate(tpl);
      setUploadSuccess(
        'Đã lưu "Mẫu số 6 - Danh sách thành viên công ty trách nhiệm hữu hạn hai thành viên trở lên" vào kho Cloud (Hồ sơ Sở Tài chính).'
      );
    } catch (err) {
      setUploadError(
        err instanceof Error ? err.message : 'Không thể lưu Mẫu số 6 lên Cloud lúc này.'
      );
    } finally {
      setBusyAction(false);
    }
  };

  const handleDownloadMau6Docx = () => {
    const buffer = buildMau6DanhSachThanhVienDocxBuffer();
    const blob = new Blob([buffer], {
      type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    });
    triggerBlobDownload(blob, 'Mau_so_6_Danh_sach_thanh_vien_TNHH_2TV.docx');
  };

  const handleUploadDieuLe2tvToCloud = async () => {
    setUploadError(null);
    setBusyAction(true);
    try {
      const tpl = createDieuLeTnhh2tvTemplate();
      await onSaveTemplate(tpl);
      setUploadSuccess(
        'Đã lưu "Điều lệ Công ty trách nhiệm hữu hạn hai thành viên trở lên" vào kho Cloud (Hồ sơ Sở Tài chính).'
      );
    } catch (err) {
      setUploadError(
        err instanceof Error ? err.message : 'Không thể lưu Điều lệ Công ty TNHH 2TV lên Cloud lúc này.'
      );
    } finally {
      setBusyAction(false);
    }
  };

  const handleDownloadDieuLe2tvDocx = () => {
    const buffer = buildDieuLeTnhh2tvDocxBuffer();
    const blob = new Blob([buffer], {
      type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    });
    triggerBlobDownload(blob, 'Dieu_le_Cong_ty_TNHH_2TV_tro_len.docx');
  };

  const handleUploadDieuLe1tvToCloud = async () => {
    setUploadError(null);
    setBusyAction(true);
    try {
      const tpl = createDieuLeTnhh1tvTemplate();
      await onSaveTemplate(tpl);
      setUploadSuccess(
        'Đã lưu "Điều lệ Công ty trách nhiệm hữu hạn một thành viên" vào kho Cloud (Hồ sơ Sở Tài chính).'
      );
    } catch (err) {
      setUploadError(
        err instanceof Error ? err.message : 'Không thể lưu Điều lệ Công ty TNHH 1TV lên Cloud lúc này.'
      );
    } finally {
      setBusyAction(false);
    }
  };

  const handleDownloadDieuLe1tvDocx = () => {
    const buffer = buildDieuLeTnhh1tvDocxBuffer();
    const blob = new Blob([buffer], {
      type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    });
    triggerBlobDownload(blob, 'Dieu_le_Cong_ty_TNHH_1TV.docx');
  };

  const handleUploadDieuLeCtcpToCloud = async () => {
    setUploadError(null);
    setBusyAction(true);
    try {
      const tpl = createDieuLeCtcpTemplate();
      await onSaveTemplate(tpl);
      setUploadSuccess(
        'Đã lưu "Điều lệ Công ty cổ phần" vào kho Cloud (Hồ sơ Sở Tài chính).'
      );
    } catch (err) {
      setUploadError(
        err instanceof Error ? err.message : 'Không thể lưu Điều lệ Công ty cổ phần lên Cloud lúc này.'
      );
    } finally {
      setBusyAction(false);
    }
  };

  const handleDownloadDieuLeCtcpDocx = () => {
    const buffer = buildDieuLeCtcpDocxBuffer();
    const blob = new Blob([buffer], {
      type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    });
    triggerBlobDownload(blob, 'Dieu_le_Cong_ty_Co_phan.docx');
  };

  const handleUploadMau1DntnToCloud = async () => {
    setUploadError(null);
    setBusyAction(true);
    try {
      const tpl = createMau1DangKyDntnTemplate();
      await onSaveTemplate(tpl);
      setUploadSuccess(
        'Đã lưu "Mẫu số 1 - Giấy đề nghị đăng ký doanh nghiệp tư nhân" vào kho Cloud (Hồ sơ Sở Tài chính).'
      );
    } catch (err) {
      setUploadError(
        err instanceof Error ? err.message : 'Không thể lưu Mẫu số 1 lên Cloud lúc này.'
      );
    } finally {
      setBusyAction(false);
    }
  };

  const handleDownloadMau1DntnDocx = () => {
    const buffer = buildMau1DangKyDntnDocxBuffer();
    const blob = new Blob([buffer], {
      type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    });
    triggerBlobDownload(blob, 'Mau_so_1_Dang_ky_doanh_nghiep_tu_nhan.docx');
  };

  const handleUploadMau2Tnhh1tvToCloud = async () => {
    setUploadError(null);
    setBusyAction(true);
    try {
      const tpl = createMau2DangKyTnhh1tvTemplate();
      await onSaveTemplate(tpl);
      setUploadSuccess(
        'Đã lưu "Mẫu số 2 - Giấy đề nghị đăng ký Công ty TNHH một thành viên" vào kho Cloud (Hồ sơ Sở Tài chính).'
      );
    } catch (err) {
      setUploadError(
        err instanceof Error ? err.message : 'Không thể lưu Mẫu số 2 lên Cloud lúc này.'
      );
    } finally {
      setBusyAction(false);
    }
  };

  const handleDownloadMau2Tnhh1tvDocx = () => {
    const buffer = buildMau2DangKyTnhh1tvDocxBuffer();
    const blob = new Blob([buffer], {
      type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    });
    triggerBlobDownload(blob, 'Mau_so_2_Dang_ky_Cong_ty_TNHH_1TV.docx');
  };

  return (
    <div className="space-y-6">
      <div className="flex flex-wrap items-start justify-between gap-4">
        <div>
          <div className="flex items-center gap-2 text-xs font-medium text-[#1E3A5F]">
            <Cloud className="h-3.5 w-3.5" />
            <span>KHO BIỂU MẪU CLOUD · PHÂN LOẠI 3 NHÓM CƠ QUAN</span>
          </div>
          <h2 className="mt-1 text-xl font-semibold text-slate-900">
            Kho biểu mẫu Word (.docx) trên Cloud
          </h2>
          <p className="mt-1 text-sm text-slate-500">
            Quản lý tập trung biểu mẫu chuẩn cho Sở Tài chính, Bảo hiểm xã hội và Cơ quan Thuế — tự động giữ nguyên 100% định dạng gốc và phân quyền sử dụng theo tài khoản.
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2 shrink-0">
          {isSignedIn && (
            <button
              type="button"
              onClick={() => void onRefreshCloud()}
              disabled={cloudLoading || busyAction}
              className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3.5 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-50 whitespace-nowrap cursor-pointer"
            >
              <RefreshCw className={`h-3.5 w-3.5 ${cloudLoading ? 'animate-spin' : ''}`} />
              Đồng bộ Cloud
            </button>
          )}

          {isSuperAdmin && templates.length > 0 && !confirmClearAll && (
            <button
              type="button"
              onClick={() => setConfirmClearAll(true)}
              disabled={busyAction}
              className="inline-flex items-center gap-1.5 rounded-md border border-red-200 bg-white px-3.5 py-2 text-xs font-medium text-red-700 hover:bg-red-50 disabled:opacity-50 whitespace-nowrap cursor-pointer"
            >
              <Trash2 className="h-3.5 w-3.5" />
              Xóa sạch kho mẫu
            </button>
          )}

          {isSuperAdmin && confirmClearAll && (
            <div className="inline-flex items-center gap-2 rounded-md border border-red-300 bg-red-50 px-3 py-1.5 text-xs">
              <span className="font-medium text-red-900">Xóa toàn bộ {templates.length} mẫu?</span>
              <button
                type="button"
                disabled={busyAction}
                onClick={() => void handleConfirmClearAll()}
                className="rounded bg-red-700 px-2.5 py-1 text-xs font-medium text-white hover:bg-red-800 cursor-pointer"
              >
                {busyAction ? 'Đang xóa...' : 'Xác nhận'}
              </button>
              <button
                type="button"
                onClick={() => setConfirmClearAll(false)}
                className="text-xs text-slate-600 hover:text-slate-900 cursor-pointer"
              >
                Hủy
              </button>
            </div>
          )}

          {isSuperAdmin && (
            <>
              <button
                type="button"
                disabled={busyAction}
                onClick={() => fileInputRef.current?.click()}
                className="inline-flex items-center gap-1.5 rounded-md bg-[#1E3A5F] px-4 py-2 text-xs font-medium text-white hover:bg-[#162C49] disabled:opacity-50 whitespace-nowrap cursor-pointer"
              >
                <FileUp className="h-3.5 w-3.5" />
                Tải lên mẫu Cloud (.docx)
              </button>
              <input
                ref={fileInputRef}
                type="file"
                accept=".docx"
                className="hidden"
                onChange={(e) => {
                  const f = e.target.files?.[0];
                  if (f) void handleFilePick(f);
                  e.target.value = '';
                }}
              />
            </>
          )}
        </div>
      </div>

      {/* Thông báo quyền truy cập đối với tài khoản chưa đăng nhập / chưa cấp quyền / tài khoản con */}
      {!isSignedIn && (
        <div className="rounded-lg border border-slate-200 bg-white p-6 flex flex-wrap items-center justify-between gap-4">
          <div className="space-y-1 max-w-2xl">
            <div className="flex items-center gap-2 text-sm font-semibold text-slate-900">
              <Lock className="h-4 w-4 text-[#1E3A5F]" />
              <span>Đăng nhập Google để truy cập Kho biểu mẫu Cloud</span>
            </div>
            <p className="text-xs text-slate-500 leading-relaxed">
              Kho biểu mẫu Word chuẩn được lưu trữ tập trung trên Cloud và quản trị bởi{' '}
              <strong className="font-mono text-slate-700">{SUPER_ADMIN_EMAIL}</strong>. Vui lòng đăng nhập tài khoản Google của bạn để tải bộ mẫu được phân quyền.
            </p>
          </div>
          <button
            type="button"
            onClick={() => void onSignIn()}
            className="inline-flex items-center gap-1.5 rounded-md bg-[#1E3A5F] px-4 py-2 text-xs font-medium text-white hover:bg-[#162C49] cursor-pointer"
          >
            <LogIn className="h-3.5 w-3.5" />
            Đăng nhập bằng Google
          </button>
        </div>
      )}

      {isSignedIn && !isSuperAdmin && !isActiveSubAccount && (
        <div className="rounded-lg border border-amber-200 bg-amber-50 p-5 flex flex-wrap items-center justify-between gap-4">
          <div className="space-y-1 max-w-2xl">
            <div className="flex items-center gap-2 text-sm font-semibold text-amber-950">
              <Lock className="h-4 w-4 text-amber-700" />
              <span>
                {isSuspendedSubAccount
                  ? 'Quyền truy cập kho biểu mẫu của tài khoản này đang bị tạm khóa'
                  : 'Tài khoản của bạn chưa được cấp quyền sử dụng bộ mẫu Cloud'}
              </span>
            </div>
            <p className="text-xs text-amber-900/90 leading-relaxed">
              Vui lòng liên hệ quản trị viên tối cao{' '}
              <strong className="font-mono">{SUPER_ADMIN_EMAIL}</strong> để được kích hoạt và phân quyền thể loại hồ sơ (Sở Tài chính, Bảo hiểm xã hội, Cơ quan Thuế).
            </p>
          </div>
          <button
            type="button"
            onClick={() => void onRefreshCloud()}
            disabled={cloudLoading}
            className="inline-flex items-center gap-1.5 rounded-md border border-amber-300 bg-white px-3.5 py-2 text-xs font-medium text-amber-950 hover:bg-amber-100 cursor-pointer"
          >
            <RefreshCw className={`h-3.5 w-3.5 ${cloudLoading ? 'animate-spin' : ''}`} />
            Kiểm tra lại quyền
          </button>
        </div>
      )}

      {isActiveSubAccount && subAccountPermission && (
        <div className="rounded-lg border border-slate-200 bg-slate-50 px-4 py-3 text-xs text-slate-700 flex flex-wrap items-center justify-between gap-2">
          <div className="flex items-center gap-2">
            <ShieldCheck className="h-4 w-4 text-[#1E3A5F] shrink-0" />
            <span>
              Tài khoản con được phân quyền sử dụng:{' '}
              <strong className="text-slate-900">
                {subAccountPermission.allowedCategories
                  .map((c) => TEN_THE_LOAI_HO_SO[c])
                  .join(' · ')}
              </strong>{' '}
              ({subAccountPermission.allowAllInCategories
                ? 'Toàn bộ mẫu hiệu lực trong thể loại'
                : `${subAccountPermission.allowedTemplateIds.length} biểu mẫu chỉ định`})
            </span>
          </div>
          <span className="text-slate-500">Chế độ sử dụng (chỉ đọc)</span>
        </div>
      )}

      {uploadError && (
        <div className="rounded-md border border-red-200 bg-red-50 px-4 py-3 text-sm text-red-800">
          {uploadError}
        </div>
      )}

      {uploadSuccess && (
        <div className="rounded-md border border-emerald-200 bg-emerald-50 px-4 py-3 text-sm text-emerald-900 flex items-center justify-between">
          <span className="flex items-center gap-2">
            <CheckCircle2 className="h-4 w-4 text-emerald-700 shrink-0" />
            {uploadSuccess}
          </span>
          <button
            type="button"
            onClick={() => setUploadSuccess(null)}
            className="text-xs text-emerald-800 underline cursor-pointer"
          >
            Đóng
          </button>
        </div>
      )}

      {/* Khung cấu hình khi Super Admin chọn file .docx để nạp lên Cloud */}
      {isSuperAdmin && pendingFile && (
        <form
          onSubmit={handleSaveNewTemplate}
          className="rounded-lg border border-slate-300 bg-white p-6 space-y-5"
        >
          <div className="flex flex-wrap items-start justify-between gap-4 border-b border-slate-200 pb-4">
            <div>
              <h3 className="text-base font-semibold text-slate-900">
                Nạp biểu mẫu mới lên Cloud: {pendingFile.name}
              </h3>
              <p className="mt-1 text-xs text-slate-500">
                Đã tự động quét XML và nhận diện{' '}
                <strong className="font-mono text-slate-800">{pendingFile.fields.length}</strong> trường đơn,{' '}
                <strong className="font-mono text-slate-800">{pendingFile.loops.length}</strong> vòng lặp/điều kiện
                {pendingFile.customFields.length > 0 &&
                  ` (gồm ${pendingFile.customFields.length} trường tùy biến mới sẽ tự động hiện trên form nhập liệu)`}.
              </p>
            </div>
            <button
              type="button"
              onClick={() => setPendingFile(null)}
              className="text-xs text-slate-500 hover:text-slate-900 cursor-pointer"
            >
              Hủy bỏ
            </button>
          </div>

          {/* Chọn Thể loại hồ sơ (3 nhóm cơ quan) */}
          <div>
            <label className="block text-xs font-semibold text-slate-800 mb-2">
              Thể loại hồ sơ (Cơ quan tiếp nhận) *
            </label>
            <div className="grid grid-cols-1 gap-3 md:grid-cols-3">
              {DANH_SACH_THE_LOAI.map((cat, idx) => {
                const selected = theLoai === cat;
                return (
                  <button
                    key={cat}
                    type="button"
                    onClick={() => handleChangeUploadCategory(cat)}
                    className={`rounded-lg border p-3 text-left transition-colors cursor-pointer ${
                      selected
                        ? 'border-[#1E3A5F] bg-[#1E3A5F]/[0.05]'
                        : 'border-slate-200 bg-white hover:bg-slate-50'
                    }`}
                  >
                    <div className="text-sm font-semibold text-slate-900">
                      {idx + 1}. {TEN_THE_LOAI_HO_SO[cat]}
                    </div>
                    <div className="mt-0.5 text-[11px] text-slate-500 leading-snug">
                      {MO_TA_THE_LOAI_HO_SO[cat]}
                    </div>
                  </button>
                );
              })}
            </div>
          </div>

          <div className="grid grid-cols-1 gap-4 md:grid-cols-3">
            <div className="md:col-span-2">
              <label className="block text-xs font-medium text-slate-700 mb-1.5">
                Tên biểu mẫu *
              </label>
              <input
                type="text"
                className={inputCls}
                value={tenBieuMau}
                onChange={(e) => setTenBieuMau(e.target.value)}
                required
              />
            </div>

            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1.5">
                Nhóm văn bản
              </label>
              <select
                className={inputCls}
                value={nhom}
                onChange={(e) => setNhom(e.target.value as NhomBieuMau)}
              >
                {(Object.keys(TEN_NHOM_BIEU_MAU) as NhomBieuMau[]).map((k) => (
                  <option key={k} value={k}>
                    {TEN_NHOM_BIEU_MAU[k]}
                  </option>
                ))}
              </select>
            </div>

            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1.5">
                Hậu tố tên file xuất (không dấu)
              </label>
              <input
                type="text"
                className={`${inputCls} font-mono`}
                placeholder="VD: GiayDeNghi, MauTK3TS, QDBoNhiemKeToan"
                value={hauToFile}
                onChange={(e) => setHauToFile(e.target.value)}
              />
              <p className="mt-1 text-xs text-slate-500 font-mono">
                Xuất thành: {`{{ten_viet_tat}}`}_{sanitizeFilePrefix(hauToFile || 'Mau')}.docx
              </p>
            </div>

            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1.5">
                Căn cứ pháp lý / Thông tư ban hành
              </label>
              <input
                type="text"
                className={inputCls}
                value={canCuPhapLy}
                onChange={(e) => setCanCuPhapLy(e.target.value)}
              />
            </div>

            <div className="grid grid-cols-2 gap-3">
              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1.5">
                  Phiên bản
                </label>
                <input
                  type="text"
                  className={`${inputCls} font-mono`}
                  value={phienBan}
                  onChange={(e) => setPhienBan(e.target.value)}
                />
              </div>
              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1.5">
                  Ngày áp dụng
                </label>
                <input
                  type="date"
                  className={`${inputCls} font-mono tabular-nums`}
                  value={ngayApDung}
                  onChange={(e) => setNgayApDung(e.target.value)}
                />
              </div>
            </div>
          </div>

          <div>
            <label className="block text-xs font-medium text-slate-700 mb-2">
              Loại hồ sơ / thủ tục thuộc {TEN_THE_LOAI_HO_SO[theLoai]} (bỏ trống = dùng chung cho cả thể loại)
            </label>
            <div className="flex flex-wrap gap-3">
              {LOAI_HO_SO_THEO_THE_LOAI[theLoai].map((nv) => (
                <label
                  key={nv}
                  className="inline-flex items-center gap-2 text-sm text-slate-700 cursor-pointer"
                >
                  <input
                    type="checkbox"
                    className="h-4 w-4 accent-[#1E3A5F]"
                    checked={apDungNghiepVu.includes(nv)}
                    onChange={() => handleToggleNghiepVu(nv)}
                  />
                  <span>{TEN_LOAI_HO_SO[nv]}</span>
                </label>
              ))}
            </div>
          </div>

          <div>
            <label className="block text-xs font-medium text-slate-700 mb-2">
              Loại hình doanh nghiệp áp dụng (bỏ trống = áp dụng mọi loại hình)
            </label>
            <div className="flex flex-wrap gap-3">
              {(Object.keys(TEN_LOAI_HINH) as LoaiHinhDoanhNghiep[]).map((lh) => (
                <label
                  key={lh}
                  className="inline-flex items-center gap-2 text-sm text-slate-700 cursor-pointer"
                >
                  <input
                    type="checkbox"
                    className="h-4 w-4 accent-[#1E3A5F]"
                    checked={apDungLoaiHinh.includes(lh)}
                    onChange={() => handleToggleLoaiHinh(lh)}
                  />
                  <span>{TEN_LOAI_HINH[lh]}</span>
                </label>
              ))}
            </div>
          </div>

          {/* Danh sách trường phát hiện */}
          <div className="rounded-md bg-slate-50 border border-slate-200 p-3.5 space-y-2 text-xs">
            <div className="font-semibold text-slate-800">
              Trường nhận diện được trong file Word ({pendingFile.fields.length}):
            </div>
            <div className="font-mono text-slate-600 leading-relaxed">
              {pendingFile.fields.length > 0
                ? pendingFile.fields.map((f) => `{{${f}}}`).join('  ·  ')
                : 'Chưa phát hiện thẻ {{...}} nào trong file này.'}
            </div>
            {pendingFile.loops.length > 0 && (
              <div className="pt-1 font-mono text-slate-600">
                <strong className="font-sans text-slate-800">Vòng lặp / Điều kiện: </strong>
                {pendingFile.loops.map((l) => `{#${l}}`).join('  ·  ')}
              </div>
            )}
          </div>

          <div className="flex justify-end gap-3">
            <button
              type="button"
              onClick={() => setPendingFile(null)}
              className="rounded-md border border-slate-300 bg-white px-4 py-2 text-sm font-medium text-slate-700 hover:bg-slate-50 cursor-pointer"
            >
              Hủy
            </button>
            <button
              type="submit"
              disabled={busyAction}
              className="rounded-md bg-[#1E3A5F] px-5 py-2 text-sm font-medium text-white hover:bg-[#162C49] disabled:opacity-50 cursor-pointer"
            >
              {busyAction ? 'Đang tải lên Cloud...' : 'Lưu lên kho Cloud'}
            </button>
          </div>
        </form>
      )}

      {/* 3 Thể loại hồ sơ lớn */}
      <div className="grid grid-cols-1 gap-3 sm:grid-cols-2 lg:grid-cols-4">
        <button
          type="button"
          onClick={() => {
            setFilterTheLoai('ALL');
            setFilterNghiepVu('ALL');
          }}
          className={`rounded-lg border p-3.5 text-left transition-colors cursor-pointer ${
            filterTheLoai === 'ALL'
              ? 'border-[#1E3A5F] bg-[#1E3A5F] text-white'
              : 'border-slate-200 bg-white text-slate-800 hover:bg-slate-50'
          }`}
        >
          <div className="flex items-center justify-between">
            <span className="text-xs font-semibold">Tất cả thể loại</span>
            <span
              className={`font-mono text-sm font-semibold tabular-nums ${
                filterTheLoai === 'ALL' ? 'text-slate-100' : 'text-[#1E3A5F]'
              }`}
            >
              {totalMatchingStatus}
            </span>
          </div>
          <p
            className={`mt-1 text-[11px] leading-snug ${
              filterTheLoai === 'ALL' ? 'text-slate-200' : 'text-slate-500'
            }`}
          >
            Xem toàn bộ biểu mẫu Sở Tài chính, BHXH và Cơ quan Thuế
          </p>
        </button>

        {DANH_SACH_THE_LOAI.map((cat, idx) => {
          const active = filterTheLoai === cat;
          return (
            <button
              key={cat}
              type="button"
              onClick={() => {
                setFilterTheLoai(cat);
                setFilterNghiepVu('ALL');
              }}
              className={`rounded-lg border p-3.5 text-left transition-colors cursor-pointer ${
                active
                  ? 'border-[#1E3A5F] bg-[#1E3A5F] text-white'
                  : 'border-slate-200 bg-white text-slate-800 hover:bg-slate-50'
              }`}
            >
              <div className="flex items-center justify-between gap-2">
                <span className="text-xs font-semibold">
                  {idx + 1}. {TEN_THE_LOAI_HO_SO[cat]}
                </span>
                <span
                  className={`font-mono text-sm font-semibold tabular-nums ${
                    active ? 'text-slate-100' : 'text-[#1E3A5F]'
                  }`}
                >
                  {countByCategory[cat]}
                </span>
              </div>
              <p
                className={`mt-1 text-[11px] leading-snug line-clamp-2 ${
                  active ? 'text-slate-200' : 'text-slate-500'
                }`}
              >
                {MO_TA_THE_LOAI_HO_SO[cat]}
              </p>
            </button>
          );
        })}
      </div>

      {/* Bộ mẫu chuẩn Sở Tài chính dựng sẵn theo yêu cầu (Super Admin) */}
      {isSuperAdmin && (filterTheLoai === 'ALL' || filterTheLoai === 'SO_TAI_CHINH') && (
        <div className="rounded-lg border border-slate-200 bg-slate-50/90 divide-y divide-slate-200">
          <div className="px-4 py-3.5 flex flex-wrap items-center justify-between gap-3">
            <div className="min-w-0">
              <div className="text-xs font-semibold text-slate-900">
                Mẫu số 2 - Giấy đề nghị đăng ký Công ty TNHH một thành viên
              </div>
              <p className="mt-0.5 text-xs text-slate-500">
                Hồ sơ Sở Tài chính · Thông tư 68/2025/TT-BTC, NĐ 168/2025/NĐ-CP &amp; NĐ 296/2026/NĐ-CP · Đầy đủ 12 mục + Phụ lục Cam kết NĐT nước ngoài (tự ẩn/hiện): Chủ sở hữu cá nhân/tổ chức (bảng 13 cột NĐDUQ giữ CCCD 1 hàng), ngành nghề 4 cột, nguồn vốn &amp; 6 loại tài sản góp vốn, lặp nhiều NĐDPL, bảng đăng ký thuế (10.1–10.9) và BHXH căn thẳng cột dọc.
              </p>
            </div>
            <div className="flex flex-wrap items-center gap-2 shrink-0">
              <button
                type="button"
                onClick={handleDownloadMau2Tnhh1tvDocx}
                className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-100 whitespace-nowrap cursor-pointer"
              >
                <Download className="h-3.5 w-3.5" />
                Tải file Word mẫu (.docx)
              </button>
              <button
                type="button"
                disabled={busyAction}
                onClick={() => void handleUploadMau2Tnhh1tvToCloud()}
                className="inline-flex items-center gap-1.5 rounded-md bg-[#1E3A5F] px-3.5 py-1.5 text-xs font-medium text-white hover:bg-[#162C49] disabled:opacity-50 whitespace-nowrap cursor-pointer"
              >
                <Cloud className="h-3.5 w-3.5" />
                {busyAction
                  ? 'Đang lưu Cloud...'
                  : hasMau2Tnhh1tv
                  ? 'Cập nhật lại Mẫu số 2 lên Cloud'
                  : 'Nạp Mẫu số 2 lên Cloud'}
              </button>
            </div>
          </div>

          <div className="px-4 py-3.5 flex flex-wrap items-center justify-between gap-3">
            <div className="min-w-0">
              <div className="text-xs font-semibold text-slate-900">
                Mẫu số 1 - Giấy đề nghị đăng ký doanh nghiệp tư nhân
              </div>
              <p className="mt-0.5 text-xs text-slate-500">
                Hồ sơ Sở Tài chính · Thông tư 68/2025/TT-BTC &amp; NĐ 168/2025/NĐ-CP · Đầy đủ 7 mục: Chủ DNTN &amp; địa chỉ 2 cấp, tình trạng thành lập/chuyển đổi, tên DN, trụ sở chính, bảng ngành nghề 4 cột, vốn đầu tư &amp; bảng 6 loại tài sản góp vốn, bảng đăng ký thuế (6.1–6.9), BHXH và cam kết ký tên.
              </p>
            </div>
            <div className="flex flex-wrap items-center gap-2 shrink-0">
              <button
                type="button"
                onClick={handleDownloadMau1DntnDocx}
                className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-100 whitespace-nowrap cursor-pointer"
              >
                <Download className="h-3.5 w-3.5" />
                Tải file Word mẫu (.docx)
              </button>
              <button
                type="button"
                disabled={busyAction}
                onClick={() => void handleUploadMau1DntnToCloud()}
                className="inline-flex items-center gap-1.5 rounded-md bg-[#1E3A5F] px-3.5 py-1.5 text-xs font-medium text-white hover:bg-[#162C49] disabled:opacity-50 whitespace-nowrap cursor-pointer"
              >
                <Cloud className="h-3.5 w-3.5" />
                {busyAction
                  ? 'Đang lưu Cloud...'
                  : hasMau1Dntn
                  ? 'Cập nhật lại Mẫu số 1 lên Cloud'
                  : 'Nạp Mẫu số 1 lên Cloud'}
              </button>
            </div>
          </div>

          <div className="px-4 py-3.5 flex flex-wrap items-center justify-between gap-3">
            <div className="min-w-0">
              <div className="text-xs font-semibold text-slate-900">
                Điều lệ Công ty cổ phần
              </div>
              <p className="mt-0.5 text-xs text-slate-500">
                Hồ sơ Sở Tài chính · 6 Chương 57 Điều (LDN 2020 &amp; Luật 76/2025/QH15), bảng cổ đông sáng lập 7 cột, bảng ngành nghề 4 cột, bảng vốn góp &amp; loại cổ phần 9 cột gộp 4 tầng, bảng cổ phần đăng ký mua 7 cột, HĐQT và khu vực ký tất cả cổ đông sáng lập.
              </p>
            </div>
            <div className="flex flex-wrap items-center gap-2 shrink-0">
              <button
                type="button"
                onClick={handleDownloadDieuLeCtcpDocx}
                className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-100 whitespace-nowrap cursor-pointer"
              >
                <Download className="h-3.5 w-3.5" />
                Tải file Word mẫu (.docx)
              </button>
              <button
                type="button"
                disabled={busyAction}
                onClick={() => void handleUploadDieuLeCtcpToCloud()}
                className="inline-flex items-center gap-1.5 rounded-md bg-[#1E3A5F] px-3.5 py-1.5 text-xs font-medium text-white hover:bg-[#162C49] disabled:opacity-50 whitespace-nowrap cursor-pointer"
              >
                <Cloud className="h-3.5 w-3.5" />
                {busyAction
                  ? 'Đang lưu Cloud...'
                  : hasDieuLeCtcp
                  ? 'Cập nhật lại Điều lệ CTCP lên Cloud'
                  : 'Nạp Điều lệ CTCP lên Cloud'}
              </button>
            </div>
          </div>

          <div className="px-4 py-3.5 flex flex-wrap items-center justify-between gap-3">
            <div className="min-w-0">
              <div className="text-xs font-semibold text-slate-900">
                Điều lệ Công ty trách nhiệm hữu hạn một thành viên
              </div>
              <p className="mt-0.5 text-xs text-slate-500">
                Hồ sơ Sở Tài chính · VI Chương 25 Điều (LDN 2020 &amp; Luật 76/2025/QH15), thông tin Chủ sở hữu, bảng ngành nghề 4 cột (tự ghép chi tiết), thông tin NDD pháp luật, vốn điều lệ, cơ cấu quản lý và khung ký Chủ sở hữu.
              </p>
            </div>
            <div className="flex flex-wrap items-center gap-2 shrink-0">
              <button
                type="button"
                onClick={handleDownloadDieuLe1tvDocx}
                className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-100 whitespace-nowrap cursor-pointer"
              >
                <Download className="h-3.5 w-3.5" />
                Tải file Word mẫu (.docx)
              </button>
              <button
                type="button"
                disabled={busyAction}
                onClick={() => void handleUploadDieuLe1tvToCloud()}
                className="inline-flex items-center gap-1.5 rounded-md bg-[#1E3A5F] px-3.5 py-1.5 text-xs font-medium text-white hover:bg-[#162C49] disabled:opacity-50 whitespace-nowrap cursor-pointer"
              >
                <Cloud className="h-3.5 w-3.5" />
                {busyAction
                  ? 'Đang lưu Cloud...'
                  : hasDieuLe1tv
                  ? 'Cập nhật lại Điều lệ 1TV lên Cloud'
                  : 'Nạp Điều lệ 1TV lên Cloud'}
              </button>
            </div>
          </div>

          <div className="px-4 py-3.5 flex flex-wrap items-center justify-between gap-3">
            <div className="min-w-0">
              <div className="text-xs font-semibold text-slate-900">
                Điều lệ Công ty trách nhiệm hữu hạn hai thành viên trở lên
              </div>
              <p className="mt-0.5 text-xs text-slate-500">
                Hồ sơ Sở Tài chính · 6 Chương 29 Điều (LDN 2020 &amp; Luật 76/2025/QH15), bảng thành viên 7 cột, bảng ngành nghề 4 cột, bảng vốn góp 9 cột gộp 3 tầng + dòng Tổng số và khu vực ký tất cả thành viên.
              </p>
            </div>
            <div className="flex flex-wrap items-center gap-2 shrink-0">
              <button
                type="button"
                onClick={handleDownloadDieuLe2tvDocx}
                className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-100 whitespace-nowrap cursor-pointer"
              >
                <Download className="h-3.5 w-3.5" />
                Tải file Word mẫu (.docx)
              </button>
              <button
                type="button"
                disabled={busyAction}
                onClick={() => void handleUploadDieuLe2tvToCloud()}
                className="inline-flex items-center gap-1.5 rounded-md bg-[#1E3A5F] px-3.5 py-1.5 text-xs font-medium text-white hover:bg-[#162C49] disabled:opacity-50 whitespace-nowrap cursor-pointer"
              >
                <Cloud className="h-3.5 w-3.5" />
                {busyAction
                  ? 'Đang lưu Cloud...'
                  : hasDieuLe2tv
                  ? 'Cập nhật lại Điều lệ 2TV lên Cloud'
                  : 'Nạp Điều lệ 2TV lên Cloud'}
              </button>
            </div>
          </div>

          <div className="px-4 py-3.5 flex flex-wrap items-center justify-between gap-3">
            <div className="min-w-0">
              <div className="text-xs font-semibold text-slate-900">
                Mẫu số 6 - Danh sách thành viên công ty trách nhiệm hữu hạn hai thành viên trở lên
              </div>
              <p className="mt-0.5 text-xs text-slate-500">
                Hồ sơ Sở Tài chính · Khổ A4 ngang, bảng 14 cột (1..14), tự quy đổi vốn góp (triệu đồng), ghép 3 dòng giấy tờ pháp lý (Cột 5) và chừa ô ký thành viên (Cột 13).
              </p>
            </div>
            <div className="flex flex-wrap items-center gap-2 shrink-0">
              <button
                type="button"
                onClick={handleDownloadMau6Docx}
                className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-100 whitespace-nowrap cursor-pointer"
              >
                <Download className="h-3.5 w-3.5" />
                Tải file Word mẫu (.docx)
              </button>
              <button
                type="button"
                disabled={busyAction}
                onClick={() => void handleUploadMau6ToCloud()}
                className="inline-flex items-center gap-1.5 rounded-md bg-[#1E3A5F] px-3.5 py-1.5 text-xs font-medium text-white hover:bg-[#162C49] disabled:opacity-50 whitespace-nowrap cursor-pointer"
              >
                <Cloud className="h-3.5 w-3.5" />
                {busyAction
                  ? 'Đang lưu Cloud...'
                  : hasMau6Tv
                  ? 'Cập nhật lại Mẫu số 6 lên Cloud'
                  : 'Nạp Mẫu số 6 lên Cloud'}
              </button>
            </div>
          </div>

          <div className="px-4 py-3.5 flex flex-wrap items-center justify-between gap-3">
            <div className="min-w-0">
              <div className="text-xs font-semibold text-slate-900">
                Mẫu số 10 - Danh sách chủ sở hữu hưởng lợi của doanh nghiệp
              </div>
              <p className="mt-0.5 text-xs text-slate-500">
                Hồ sơ Sở Tài chính · Khổ A4 ngang, bảng 18 cột gộp ô (1..18, 14=12+13), tự điền 3 dòng giấy tờ pháp lý (Cột 5) và khung ký tên.
              </p>
            </div>
            <div className="flex flex-wrap items-center gap-2 shrink-0">
              <button
                type="button"
                onClick={handleDownloadMau68Docx}
                className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-100 whitespace-nowrap cursor-pointer"
              >
                <Download className="h-3.5 w-3.5" />
                Tải file Word mẫu (.docx)
              </button>
              <button
                type="button"
                disabled={busyAction}
                onClick={() => void handleUploadMau68ToCloud()}
                className="inline-flex items-center gap-1.5 rounded-md bg-[#1E3A5F] px-3.5 py-1.5 text-xs font-medium text-white hover:bg-[#162C49] disabled:opacity-50 whitespace-nowrap cursor-pointer"
              >
                <Cloud className="h-3.5 w-3.5" />
                {busyAction
                  ? 'Đang lưu Cloud...'
                  : hasMau68Csh
                  ? 'Cập nhật lại Mẫu số 10 lên Cloud'
                  : 'Nạp Mẫu số 10 lên Cloud'}
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Bộ lọc chi tiết */}
      <div className="flex flex-wrap items-center justify-between gap-3">
        <div className="flex flex-wrap items-center gap-3">
          {isSuperAdmin && (
            <div className="inline-flex items-center gap-1 rounded-lg bg-slate-100 p-1">
              {[
                { key: 'HIEU_LUC', label: 'Đang hiệu lực' },
                { key: 'HET_HIEU_LUC', label: 'Hết hiệu lực' },
                { key: 'ALL', label: 'Tất cả' },
              ].map((tab) => (
                <button
                  key={tab.key}
                  type="button"
                  onClick={() => setFilterStatus(tab.key as 'ALL' | 'HIEU_LUC' | 'HET_HIEU_LUC')}
                  className={`rounded-md px-3 py-1.5 text-xs font-medium whitespace-nowrap transition-colors cursor-pointer ${
                    filterStatus === tab.key
                      ? 'bg-white text-slate-900 shadow-sm'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  {tab.label}
                </button>
              ))}
            </div>
          )}

          <select
            aria-label="Lọc biểu mẫu theo loại thủ tục"
            className="rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 focus:border-[#1E3A5F] focus:outline-none"
            value={filterNghiepVu}
            onChange={(e) => setFilterNghiepVu(e.target.value as NghiepVuFilter)}
          >
            <option value="ALL">Tất cả thủ tục / loại hồ sơ</option>
            {filterTheLoai === 'ALL'
              ? DANH_SACH_THE_LOAI.map((cat, idx) => (
                  <optgroup key={cat} label={`${idx + 1}. ${TEN_THE_LOAI_HO_SO[cat]}`}>
                    {LOAI_HO_SO_THEO_THE_LOAI[cat].map((nv) => (
                      <option key={nv} value={nv}>
                        {TEN_LOAI_HO_SO[nv]}
                      </option>
                    ))}
                  </optgroup>
                ))
              : LOAI_HO_SO_THEO_THE_LOAI[filterTheLoai].map((nv) => (
                  <option key={nv} value={nv}>
                    {TEN_LOAI_HO_SO[nv]}
                  </option>
                ))}
            <option value="DUNG_CHUNG">Chỉ mẫu dùng chung thể loại</option>
          </select>

          <select
            aria-label="Lọc biểu mẫu theo loại hình doanh nghiệp"
            className="rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 focus:border-[#1E3A5F] focus:outline-none"
            value={filterLoaiHinh}
            onChange={(e) => setFilterLoaiHinh(e.target.value as LoaiHinhFilter)}
          >
            <option value="ALL">Tất cả loại hình DN</option>
            {(Object.keys(TEN_LOAI_HINH) as LoaiHinhDoanhNghiep[]).map((lh) => (
              <option key={lh} value={lh}>
                {TEN_LOAI_HINH[lh]}
              </option>
            ))}
          </select>
        </div>

        <span className="text-xs text-slate-500 font-mono tabular-nums whitespace-nowrap">
          {filteredTemplates.length} biểu mẫu
        </span>
      </div>

      {/* Bảng quản lý phiên bản & phân loại biểu mẫu */}
      <div className="overflow-x-auto rounded-lg border border-slate-200 bg-white">
        <table className="w-full table-auto text-left text-sm">
          <thead className="border-b border-slate-200 bg-slate-50 text-xs font-semibold text-slate-600">
            <tr>
              <th className="px-4 py-3 min-w-[260px]">Biểu mẫu & Căn cứ pháp lý</th>
              <th className="px-3.5 py-3 min-w-[220px]">Thể loại · Thủ tục · Loại hình</th>
              <th className="px-3.5 py-3 whitespace-nowrap">Phiên bản & Trường</th>
              <th className="px-3.5 py-3 whitespace-nowrap">Lưu trữ & Hiệu lực</th>
              <th className="px-4 py-3 text-right whitespace-nowrap">Thao tác</th>
            </tr>
          </thead>
          <tbody className="divide-y divide-slate-200">
            {cloudLoading ? (
              <tr>
                <td colSpan={5} className="px-4 py-12 text-center text-slate-500">
                  Đang đồng bộ danh sách biểu mẫu từ Cloud...
                </td>
              </tr>
            ) : filteredTemplates.length === 0 ? (
              <tr>
                <td colSpan={5} className="px-4 py-12 text-center">
                  <div className="text-sm font-medium text-slate-700">
                    {templates.length === 0
                      ? isSuperAdmin
                        ? 'Kho biểu mẫu Cloud hiện đang trống'
                        : 'Chưa có biểu mẫu nào khả dụng cho tài khoản này'
                      : 'Không tìm thấy biểu mẫu phù hợp với bộ lọc hiện tại'}
                  </div>
                  <p className="mt-1 text-xs text-slate-500">
                    {templates.length === 0 && isSuperAdmin
                      ? 'Toàn bộ mẫu mặc định cũ đã được xóa sạch. Bấm "Tải lên mẫu Cloud (.docx)" để nạp bộ mẫu chuẩn theo 3 thể loại.'
                      : 'Thử chọn "Tất cả thể loại" hoặc điều chỉnh bộ lọc ở phía trên.'}
                  </p>
                </td>
              </tr>
            ) : (
              filteredTemplates.map((tpl) => {
                const cat = getTheLoaiCuaBieuMau(tpl);
                const nvList = tpl.ap_dung_nghiep_vu || [];
                const isEditing = editingId === tpl.id;
                const isConfirmingDel = confirmDeleteId === tpl.id;
                return (
                  <React.Fragment key={tpl.id}>
                    <tr className="hover:bg-slate-50/50 align-top">
                      <td className="px-4 py-3">
                        <div className="font-semibold text-slate-900 leading-snug">
                          {tpl.ten_bieu_mau}
                        </div>
                        <div className="mt-1 text-xs text-slate-500 leading-relaxed">
                          {TEN_NHOM_BIEU_MAU[tpl.nhom] || 'Biểu mẫu khác'} · {tpl.can_cu_phap_ly}
                        </div>
                        <div className="mt-1 font-mono text-[11px] text-slate-400 break-all">
                          {`{{ten_viet_tat}}`}_{tpl.hau_to_file}.docx
                        </div>
                      </td>
                      <td className="px-3.5 py-3 text-xs space-y-1 min-w-[220px] max-w-[280px]">
                        <div className="font-semibold text-[#1E3A5F]">
                          {TEN_THE_LOAI_HO_SO[cat]}
                        </div>
                        <div className="text-slate-800 leading-snug">
                          {nvList.length === 0
                            ? 'Dùng chung trong thể loại'
                            : nvList.map((nv) => TEN_LOAI_HO_SO[nv] || nv).join(' · ')}
                        </div>
                        <div className="text-slate-500 leading-snug">
                          {tpl.ap_dung_loai_hinh.length === 0
                            ? 'Mọi loại hình DN'
                            : tpl.ap_dung_loai_hinh.map((lh) => TEN_LOAI_HINH[lh]).join(', ')}
                        </div>
                      </td>
                      <td className="px-3.5 py-3 font-mono text-xs tabular-nums text-slate-700 whitespace-nowrap">
                        <div>
                          {tpl.phien_ban} ·{' '}
                          <span className="text-slate-500">
                            {formatVietnameseDateShort(tpl.ngay_ap_dung)}
                          </span>
                        </div>
                        <div className="text-slate-500 mt-1">
                          {tpl.truong_phat_hien.length} trường · {tpl.vong_lap_phat_hien.length} khối
                        </div>
                      </td>
                      <td className="px-3.5 py-3 text-xs whitespace-nowrap space-y-1">
                        <div className="flex items-center gap-1 font-medium text-[#1E3A5F]">
                          <Cloud className="h-3.5 w-3.5" />
                          <span>Cloud</span>
                        </div>
                        <div className="font-medium">
                          {tpl.trang_thai === 'HIEU_LUC' ? (
                            <span className="text-emerald-700">Đang hiệu lực</span>
                          ) : (
                            <span className="text-slate-400">Hết hiệu lực</span>
                          )}
                        </div>
                      </td>
                      <td className="px-4 py-3 whitespace-nowrap">
                        <div className="flex items-center justify-end gap-1.5">
                          {isSuperAdmin && (
                            <button
                              type="button"
                              onClick={() => startEditClassification(tpl)}
                              className={`inline-flex items-center gap-1 rounded-md border px-2.5 py-1.5 text-xs font-medium whitespace-nowrap cursor-pointer ${
                                isEditing
                                  ? 'border-[#1E3A5F] bg-[#1E3A5F] text-white'
                                  : 'border-slate-300 bg-white text-slate-700 hover:bg-slate-50'
                              }`}
                            >
                              <SlidersHorizontal className="h-3.5 w-3.5" />
                              Phân loại
                            </button>
                          )}
                          <button
                            type="button"
                            onClick={() => handleDownloadOriginal(tpl)}
                            className="inline-flex items-center gap-1 rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap cursor-pointer"
                            title="Tải file Word mẫu gốc"
                          >
                            <Download className="h-3.5 w-3.5" />
                            Tải mẫu
                          </button>
                          {isSuperAdmin && (
                            <>
                              <button
                                type="button"
                                disabled={busyAction}
                                onClick={() => void handleToggleExpire(tpl)}
                                className="inline-flex items-center gap-1 rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap cursor-pointer"
                              >
                                <Archive className="h-3.5 w-3.5" />
                                {tpl.trang_thai === 'HIEU_LUC' ? 'Hết hạn' : 'Kích hoạt'}
                              </button>
                              {isConfirmingDel ? (
                                <div className="inline-flex items-center gap-1.5 pl-1">
                                  <button
                                    type="button"
                                    disabled={busyAction}
                                    onClick={() => void handleConfirmDeleteSingle(tpl)}
                                    className="rounded bg-red-700 px-2.5 py-1.5 text-xs font-medium text-white hover:bg-red-800 cursor-pointer"
                                  >
                                    Xóa
                                  </button>
                                  <button
                                    type="button"
                                    onClick={() => setConfirmDeleteId(null)}
                                    className="text-xs text-slate-500 hover:text-slate-900 cursor-pointer"
                                  >
                                    Hủy
                                  </button>
                                </div>
                              ) : (
                                <button
                                  type="button"
                                  onClick={() => setConfirmDeleteId(tpl.id)}
                                  className="rounded p-1.5 text-slate-400 hover:bg-red-50 hover:text-red-700 cursor-pointer"
                                  title="Xóa biểu mẫu khỏi Cloud"
                                >
                                  <Trash2 className="h-4 w-4" />
                                </button>
                              )}
                            </>
                          )}
                        </div>
                      </td>
                    </tr>

                    {isSuperAdmin && isEditing && (
                      <tr className="bg-slate-50/90">
                        <td colSpan={5} className="px-5 py-4 space-y-4">
                          <div className="grid grid-cols-1 gap-4 md:grid-cols-4">
                            <div className="md:col-span-2">
                              <label className="block text-xs font-medium text-slate-700 mb-1.5">
                                Tên biểu mẫu
                              </label>
                              <input
                                type="text"
                                className={inputCls}
                                value={editTen}
                                onChange={(e) => setEditTen(e.target.value)}
                              />
                            </div>
                            <div>
                              <label className="block text-xs font-medium text-slate-700 mb-1.5">
                                Thể loại hồ sơ
                              </label>
                              <select
                                className={inputCls}
                                value={editTheLoai}
                                onChange={(e) => {
                                  const nextCat = e.target.value as TheLoaiHoSo;
                                  setEditTheLoai(nextCat);
                                  const valid = new Set(LOAI_HO_SO_THEO_THE_LOAI[nextCat]);
                                  setEditNghiepVu((prev) => prev.filter((p) => valid.has(p)));
                                }}
                              >
                                {DANH_SACH_THE_LOAI.map((c, idx) => (
                                  <option key={c} value={c}>
                                    {idx + 1}. {TEN_THE_LOAI_HO_SO[c]}
                                  </option>
                                ))}
                              </select>
                            </div>
                            <div>
                              <label className="block text-xs font-medium text-slate-700 mb-1.5">
                                Nhóm văn bản
                              </label>
                              <select
                                className={inputCls}
                                value={editNhom}
                                onChange={(e) => setEditNhom(e.target.value as NhomBieuMau)}
                              >
                                {(Object.keys(TEN_NHOM_BIEU_MAU) as NhomBieuMau[]).map((k) => (
                                  <option key={k} value={k}>
                                    {TEN_NHOM_BIEU_MAU[k]}
                                  </option>
                                ))}
                              </select>
                            </div>
                          </div>

                          <div className="grid grid-cols-1 gap-4 md:grid-cols-4">
                            <div className="md:col-span-3">
                              <label className="block text-xs font-medium text-slate-700 mb-1.5">
                                Căn cứ pháp lý
                              </label>
                              <input
                                type="text"
                                className={inputCls}
                                value={editCanCu}
                                onChange={(e) => setEditCanCu(e.target.value)}
                              />
                            </div>
                            <div>
                              <label className="block text-xs font-medium text-slate-700 mb-1.5">
                                Phiên bản
                              </label>
                              <input
                                type="text"
                                className={`${inputCls} font-mono`}
                                value={editPhienBan}
                                onChange={(e) => setEditPhienBan(e.target.value)}
                              />
                            </div>
                          </div>

                          <div>
                            <label className="block text-xs font-medium text-slate-700 mb-2">
                              Loại thủ tục thuộc {TEN_THE_LOAI_HO_SO[editTheLoai]} (bỏ chọn hết = dùng chung thể loại)
                            </label>
                            <div className="flex flex-wrap gap-3">
                              {LOAI_HO_SO_THEO_THE_LOAI[editTheLoai].map((nv) => (
                                <label
                                  key={nv}
                                  className="inline-flex items-center gap-2 text-xs text-slate-700 cursor-pointer"
                                >
                                  <input
                                    type="checkbox"
                                    className="h-3.5 w-3.5 accent-[#1E3A5F]"
                                    checked={editNghiepVu.includes(nv)}
                                    onChange={() =>
                                      setEditNghiepVu((prev) =>
                                        prev.includes(nv)
                                          ? prev.filter((item) => item !== nv)
                                          : [...prev, nv]
                                      )
                                    }
                                  />
                                  <span>{TEN_LOAI_HO_SO[nv]}</span>
                                </label>
                              ))}
                            </div>
                          </div>

                          <div>
                            <label className="block text-xs font-medium text-slate-700 mb-2">
                              Loại hình doanh nghiệp áp dụng (bỏ chọn hết = mọi loại hình)
                            </label>
                            <div className="flex flex-wrap gap-3">
                              {(Object.keys(TEN_LOAI_HINH) as LoaiHinhDoanhNghiep[]).map((lh) => (
                                <label
                                  key={lh}
                                  className="inline-flex items-center gap-2 text-xs text-slate-700 cursor-pointer"
                                >
                                  <input
                                    type="checkbox"
                                    className="h-3.5 w-3.5 accent-[#1E3A5F]"
                                    checked={editLoaiHinh.includes(lh)}
                                    onChange={() =>
                                      setEditLoaiHinh((prev) =>
                                        prev.includes(lh)
                                          ? prev.filter((item) => item !== lh)
                                          : [...prev, lh]
                                      )
                                    }
                                  />
                                  <span>{TEN_LOAI_HINH[lh]}</span>
                                </label>
                              ))}
                            </div>
                          </div>

                          <div className="flex items-center justify-end gap-2">
                            <button
                              type="button"
                              onClick={() => setEditingId(null)}
                              className="rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap cursor-pointer"
                            >
                              Hủy
                            </button>
                            <button
                              type="button"
                              disabled={busyAction}
                              onClick={() => void handleSaveClassification(tpl)}
                              className="rounded-md bg-[#1E3A5F] px-3.5 py-1.5 text-xs font-medium text-white hover:bg-[#162C49] disabled:opacity-50 whitespace-nowrap cursor-pointer"
                            >
                              {busyAction ? 'Đang lưu...' : 'Lưu phân loại Cloud'}
                            </button>
                          </div>
                        </td>
                      </tr>
                    )}
                  </React.Fragment>
                );
              })
            )}
          </tbody>
        </table>
      </div>
    </div>
  );
};

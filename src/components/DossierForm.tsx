import React, { useMemo, useRef, useState } from 'react';
import {
  AlertCircle,
  AlertTriangle,
  Building2,
  CheckCircle2,
  Download,
  FileSpreadsheet,
  Plus,
  RotateCcw,
  Search,
  Trash2,
  Upload,
  UserCheck,
  UserPlus,
} from 'lucide-react';
import {
  MA_NGANH_BAI_BO_QD36,
  TINH_THANH_PHO_VN,
  type VsicCatalogItem,
} from '../data/catalogs';
import type {
  ChuSoHuuHuongLoiItem,
  HoSoKhachHang,
  KetQuaKiemTra,
  LoaiHinhDoanhNghiep,
  LoaiHoSo,
  NganhNgheItem,
  NguoiDaiDienItem,
  ThanhVienItem,
} from '../types/dossier';
import {
  DANH_SACH_THE_LOAI,
  docSoTienBangChu,
  formatVietnameseDateLong,
  formatVietnameseNumber,
  formatVietnamesePercent,
  ghepDiaChiTruSo,
  isValidCCCD,
  isValidEmail,
  isValidMSDNT,
  isValidVietnamPhone,
  LOAI_HO_SO_THEO_THE_LOAI,
  sanitizeFilePrefix,
  TEN_LOAI_HINH,
  TEN_LOAI_HO_SO,
  TEN_THE_LOAI_HO_SO,
  toVietnameseUpper,
} from '../utils/vietnamese';
import { downloadVsicExcelTemplate, parseVsicExcelFile } from '../utils/vsicExcel';
import {
  downloadBeneficialOwnerExcelTemplate,
  downloadMemberExcelTemplate,
  downloadRepresentativeExcelTemplate,
  parseBeneficialOwnersFromExcel,
  parseMembersFromExcel,
  parseRepresentativesFromExcel,
} from '../utils/personExcel';
import { PostIncFormSection } from './PostIncFormSection';
import { StructuredAddressField, WardCombobox } from './WardSelector';
import { getXaPhuongByTinh, normalizeAdminSearch } from '../data/vnAdminDivisions';

export type DossierTabKey =
  | 'doanh_nghiep'
  | 'nganh_nghe'
  | 'von'
  | 'thanh_vien'
  | 'nguoi_dai_dien'
  | 'chu_so_huu_huong_loi'
  | 'thue_ke_toan'
  | 'nguoi_nop'
  | 'sau_thanh_lap';

const TABS: Array<{ key: DossierTabKey; step: string; label: string }> = [
  { key: 'doanh_nghiep', step: 'a', label: 'Doanh nghiệp' },
  { key: 'nganh_nghe', step: 'b', label: 'Ngành nghề' },
  { key: 'von', step: 'c', label: 'Vốn điều lệ' },
  { key: 'thanh_vien', step: 'd', label: 'Thành viên / CĐ' },
  { key: 'nguoi_dai_dien', step: 'e', label: 'Người đại diện' },
  { key: 'chu_so_huu_huong_loi', step: 'f', label: 'CSH hưởng lợi' },
  { key: 'thue_ke_toan', step: 'g', label: 'Thuế & BHXH' },
  { key: 'nguoi_nop', step: 'h', label: 'Người nộp / UQ' },
  { key: 'sau_thanh_lap', step: 'i', label: 'Nội bộ sau TL' },
];

interface DossierFormProps {
  dossier: HoSoKhachHang;
  onChange: (updated: HoSoKhachHang) => void;
  validationResults: KetQuaKiemTra[];
  customDetectedFields: string[];
  activeTab: DossierTabKey;
  onTabChange: (tab: DossierTabKey) => void;
  onGoToExport: () => void;
  vsicCatalog: VsicCatalogItem[];
  vsicCatalogSource: string;
  isCustomVsicCatalog: boolean;
  onImportVsicCatalog: (sourceName: string, items: VsicCatalogItem[]) => Promise<void> | void;
  onResetVsicCatalog: () => Promise<void> | void;
}

const inputCls =
  'w-full rounded-md border border-slate-300 bg-white px-3 py-2 text-sm text-slate-900 placeholder:text-slate-400 focus:border-[#1E3A5F] focus:outline-none focus:ring-2 focus:ring-[#1E3A5F]/15 transition-colors';
const labelCls = 'block text-xs font-medium text-slate-700 mb-1.5';

function makeId(prefix: string): string {
  return `${prefix}_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`;
}

function normalizeSearchText(str: string): string {
  return str
    .toLowerCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/đ/g, 'd');
}

export const DossierForm: React.FC<DossierFormProps> = ({
  dossier,
  onChange,
  validationResults,
  customDetectedFields,
  activeTab,
  onTabChange,
  onGoToExport,
  vsicCatalog,
  vsicCatalogSource,
  isCustomVsicCatalog,
  onImportVsicCatalog,
  onResetVsicCatalog,
}) => {
  const [vsicQuery, setVsicQuery] = useState('');
  const [selectedMemberIdForRep, setSelectedMemberIdForRep] = useState('');
  const [excelNotice, setExcelNotice] = useState<string | null>(null);
  const [excelError, setExcelError] = useState<string | null>(null);
  const [importingExcel, setImportingExcel] = useState(false);
  const catalogFileInputRef = useRef<HTMLInputElement>(null);
  const dossierExcelInputRef = useRef<HTMLInputElement>(null);

  const [memberImportMode, setMemberImportMode] = useState<'append' | 'replace'>('append');
  const [memberExcelNotice, setMemberExcelNotice] = useState<string | null>(null);
  const [memberExcelWarnings, setMemberExcelWarnings] = useState<string[]>([]);
  const [memberExcelError, setMemberExcelError] = useState<string | null>(null);
  const [importingMemberExcel, setImportingMemberExcel] = useState(false);
  const memberExcelInputRef = useRef<HTMLInputElement>(null);

  const [repImportMode, setRepImportMode] = useState<'append' | 'replace'>('append');
  const [repExcelNotice, setRepExcelNotice] = useState<string | null>(null);
  const [repExcelWarnings, setRepExcelWarnings] = useState<string[]>([]);
  const [repExcelError, setRepExcelError] = useState<string | null>(null);
  const [importingRepExcel, setImportingRepExcel] = useState(false);
  const repExcelInputRef = useRef<HTMLInputElement>(null);

  const [cshImportMode, setCshImportMode] = useState<'append' | 'replace'>('append');
  const [cshExcelNotice, setCshExcelNotice] = useState<string | null>(null);
  const [cshExcelWarnings, setCshExcelWarnings] = useState<string[]>([]);
  const [cshExcelError, setCshExcelError] = useState<string | null>(null);
  const [importingCshExcel, setImportingCshExcel] = useState(false);
  const cshExcelInputRef = useRef<HTMLInputElement>(null);

  const errorsByTab = useMemo(() => {
    const map: Record<string, { loi: number; canhBao: number }> = {};
    for (const item of validationResults) {
      if (!map[item.nhom_tab]) map[item.nhom_tab] = { loi: 0, canhBao: 0 };
      if (item.muc_do === 'LOI') map[item.nhom_tab].loi += 1;
      else map[item.nhom_tab].canhBao += 1;
    }
    return map;
  }, [validationResults]);

  const tabIssues = useMemo(
    () => validationResults.filter((v) => v.nhom_tab === activeTab),
    [validationResults, activeTab]
  );

  const vsicMatches = useMemo(() => {
    const q = vsicQuery.trim().toLowerCase();
    if (!q) return vsicCatalog.slice(0, 10);
    const qAscii = normalizeSearchText(q);
    return vsicCatalog
      .filter((item) => {
        const lowerName = item.ten_nganh.toLowerCase();
        return (
          item.ma_nganh.includes(q) ||
          lowerName.includes(q) ||
          normalizeSearchText(lowerName).includes(qAscii)
        );
      })
      .slice(0, 25);
  }, [vsicQuery, vsicCatalog]);

  const handleImportCatalogExcel = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    setExcelError(null);
    setExcelNotice(null);
    setImportingExcel(true);
    try {
      const parsed = await parseVsicExcelFile(file);
      await onImportVsicCatalog(parsed.sourceName, parsed.items);
      setExcelNotice(
        `Đã nạp danh mục ${parsed.items.length} mã ngành cấp 4 từ "${parsed.sourceName}" (sheet ${parsed.sheetName}).`
      );
    } catch (err) {
      setExcelError(err instanceof Error ? err.message : 'Không thể đọc file Excel.');
    } finally {
      setImportingExcel(false);
    }
  };

  const handleImportDossierIndustriesExcel = async (
    e: React.ChangeEvent<HTMLInputElement>
  ) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    setExcelError(null);
    setExcelNotice(null);
    setImportingExcel(true);
    try {
      const parsed = await parseVsicExcelFile(file);
      const existingCodes = new Set(
        dossier.nganh_nghe.map((n) => n.ma_nganh.trim()).filter(Boolean)
      );
      const hasPrimary = dossier.nganh_nghe.some((n) => n.la_nganh_chinh);
      const toAdd: NganhNgheItem[] = [];
      let skipped = 0;

      for (const item of parsed.items) {
        if (existingCodes.has(item.ma_nganh)) {
          skipped += 1;
          continue;
        }
        existingCodes.add(item.ma_nganh);
        toAdd.push({
          id: makeId('nn'),
          ma_nganh: item.ma_nganh,
          ten_nganh: item.ten_nganh,
          chi_tiet: item.goi_y_chi_tiet || '',
          la_nganh_chinh: !hasPrimary && toAdd.length === 0,
        });
      }

      if (toAdd.length > 0) {
        onChange({ ...dossier, nganh_nghe: [...dossier.nganh_nghe, ...toAdd] });
      }
      setExcelNotice(
        toAdd.length > 0
          ? `Đã thêm ${toAdd.length} ngành nghề từ "${parsed.sourceName}" vào hồ sơ${
              skipped > 0 ? ` (bỏ qua ${skipped} mã đã có)` : ''
            }.`
          : `Tất cả ${parsed.items.length} mã ngành trong "${parsed.sourceName}" đều đã có trong hồ sơ.`
      );
    } catch (err) {
      setExcelError(err instanceof Error ? err.message : 'Không thể đọc file Excel.');
    } finally {
      setImportingExcel(false);
    }
  };

  const handleImportMembersExcel = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;

    setMemberExcelError(null);
    setMemberExcelNotice(null);
    setMemberExcelWarnings([]);
    setImportingMemberExcel(true);

    try {
      const parsed = await parseMembersFromExcel(file, {
        vonDieuLe: dossier.von.von_dieu_le,
        menhGiaCoPhan: dossier.von.menh_gia_co_phan || 10000,
        defaultThoiHanGop:
          dossier.von.thoi_han_gop_von || 'Trong thời hạn 90 ngày kể từ ngày được cấp GCN ĐKDN',
      });

      const existingMeaningful = dossier.thanh_vien.filter(
        (tv) => tv.ho_ten.trim() !== '' || tv.so_dinh_danh.trim() !== '' || tv.so_von_gop > 0
      );
      const nextMembers =
        memberImportMode === 'replace' ? parsed.items : [...existingMeaningful, ...parsed.items];

      onChange({ ...dossier, thanh_vien: nextMembers });
      setMemberExcelWarnings(parsed.warnings);

      const modeLabel =
        memberImportMode === 'replace' ? 'đã thay thế danh sách hiện tại' : 'đã thêm vào danh sách';
      const skippedText =
        parsed.skippedCount > 0 ? ` (bỏ qua ${parsed.skippedCount} dòng trống/không hợp lệ)` : '';
      setMemberExcelNotice(
        `Đã nhập ${parsed.items.length} thành viên/cổ đông từ "${parsed.sourceName}" (sheet "${parsed.sheetName}") — ${modeLabel}${skippedText}.`
      );
    } catch (err) {
      setMemberExcelError(
        err instanceof Error ? err.message : 'Không thể đọc file Excel thành viên/cổ đông.'
      );
    } finally {
      setImportingMemberExcel(false);
    }
  };

  const handleImportRepsExcel = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;

    setRepExcelError(null);
    setRepExcelNotice(null);
    setRepExcelWarnings([]);
    setImportingRepExcel(true);

    try {
      const parsed = await parseRepresentativesFromExcel(file);
      const existingMeaningful = dossier.nguoi_dai_dien.filter(
        (rep) => rep.ho_ten.trim() !== '' || rep.so_dinh_danh.trim() !== ''
      );
      const nextReps =
        repImportMode === 'replace' ? parsed.items : [...existingMeaningful, ...parsed.items];

      onChange({ ...dossier, nguoi_dai_dien: nextReps });
      setRepExcelWarnings(parsed.warnings);

      const modeLabel =
        repImportMode === 'replace' ? 'đã thay thế danh sách hiện tại' : 'đã thêm vào danh sách';
      const skippedText =
        parsed.skippedCount > 0 ? ` (bỏ qua ${parsed.skippedCount} dòng trống/không hợp lệ)` : '';
      setRepExcelNotice(
        `Đã nhập ${parsed.items.length} người đại diện từ "${parsed.sourceName}" (sheet "${parsed.sheetName}") — ${modeLabel}${skippedText}.`
      );
    } catch (err) {
      setRepExcelError(
        err instanceof Error ? err.message : 'Không thể đọc file Excel người đại diện.'
      );
    } finally {
      setImportingRepExcel(false);
    }
  };

  const handleImportCshExcel = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;

    setCshExcelError(null);
    setCshExcelNotice(null);
    setCshExcelWarnings([]);
    setImportingCshExcel(true);

    try {
      const parsed = await parseBeneficialOwnersFromExcel(file);
      const existingMeaningful = dossier.chu_so_huu_huong_loi.filter(
        (csh) => csh.ho_ten.trim() !== '' || csh.so_dinh_danh.trim() !== ''
      );
      const nextCsh =
        cshImportMode === 'replace' ? parsed.items : [...existingMeaningful, ...parsed.items];

      onChange({ ...dossier, chu_so_huu_huong_loi: nextCsh });
      setCshExcelWarnings(parsed.warnings);

      const modeLabel =
        cshImportMode === 'replace' ? 'đã thay thế danh sách hiện tại' : 'đã thêm vào danh sách';
      const skippedText =
        parsed.skippedCount > 0 ? ` (bỏ qua ${parsed.skippedCount} dòng trống/không hợp lệ)` : '';
      setCshExcelNotice(
        `Đã nhập ${parsed.items.length} chủ sở hữu hưởng lợi từ "${parsed.sourceName}" (sheet "${parsed.sheetName}") — ${modeLabel}${skippedText}.`
      );
    } catch (err) {
      setCshExcelError(
        err instanceof Error ? err.message : 'Không thể đọc file Excel chủ sở hữu hưởng lợi.'
      );
    } finally {
      setImportingCshExcel(false);
    }
  };

  const updateDN = <K extends keyof HoSoKhachHang['doanh_nghiep']>(
    field: K,
    value: HoSoKhachHang['doanh_nghiep'][K]
  ) => {
    const nextDN = { ...dossier.doanh_nghiep, [field]: value };
    // Tự gợi ý cơ quan tiếp nhận, nơi ký và làm mới Xã/Phường khi đổi Tỉnh/TP
    if (field === 'tinh_thanh_pho' && typeof value === 'string') {
      nextDN.co_quan_tiep_nhan = `Phòng Đăng ký kinh doanh - Sở Tài chính ${value}`;
      nextDN.noi_ky = value.replace(/^(Thành phố|Tỉnh)\s+/i, '');
      const validWards = getXaPhuongByTinh(value);
      if (
        nextDN.xa_phuong &&
        validWards.length > 0 &&
        !validWards.some(
          (w) => normalizeAdminSearch(w) === normalizeAdminSearch(nextDN.xa_phuong)
        )
      ) {
        nextDN.xa_phuong = '';
      }
    }
    onChange({
      ...dossier,
      doanh_nghiep: nextDN,
    });
  };

  const updateVon = <K extends keyof HoSoKhachHang['von']>(
    field: K,
    value: HoSoKhachHang['von'][K]
  ) => {
    const nextVon = { ...dossier.von, [field]: value };
    if (field === 'von_dieu_le' || field === 'menh_gia_co_phan') {
      const vonNum = Number(nextVon.von_dieu_le) || 0;
      const mg = Number(nextVon.menh_gia_co_phan) || 10000;
      nextVon.tong_so_co_phan = mg > 0 ? Math.floor(vonNum / mg) : 0;
    }
    // Tự cập nhật tỷ lệ % thành viên theo vốn mới nếu đã có vốn góp
    let nextThanhVien = dossier.thanh_vien;
    if (field === 'von_dieu_le' && Number(value) > 0 && dossier.thanh_vien.length > 0) {
      const totalCapital = Number(value);
      const mg = Number(nextVon.menh_gia_co_phan) || 10000;
      nextThanhVien = dossier.thanh_vien.map((tv) => ({
        ...tv,
        ty_le_gop_von: Math.round(((tv.so_von_gop / totalCapital) * 100) * 100) / 100,
        so_co_phan: mg > 0 ? Math.floor(tv.so_von_gop / mg) : 0,
      }));
    }
    onChange({
      ...dossier,
      von: nextVon,
      thanh_vien: nextThanhVien,
    });
  };

  const addNganhNghe = (ma: string, ten: string, chiTiet = '') => {
    const exists = dossier.nganh_nghe.some((n) => n.ma_nganh === ma && ma !== '');
    if (exists) return;
    const item: NganhNgheItem = {
      id: makeId('nn'),
      ma_nganh: ma,
      ten_nganh: ten,
      chi_tiet: chiTiet,
      la_nganh_chinh: dossier.nganh_nghe.length === 0,
    };
    onChange({ ...dossier, nganh_nghe: [...dossier.nganh_nghe, item] });
  };

  const updateNganhNghe = (id: string, patch: Partial<NganhNgheItem>) => {
    onChange({
      ...dossier,
      nganh_nghe: dossier.nganh_nghe.map((n) => {
        if (patch.la_nganh_chinh === true) {
          return { ...n, la_nganh_chinh: n.id === id };
        }
        return n.id === id ? { ...n, ...patch } : n;
      }),
    });
  };

  const removeNganhNghe = (id: string) => {
    const filtered = dossier.nganh_nghe.filter((n) => n.id !== id);
    if (filtered.length > 0 && !filtered.some((n) => n.la_nganh_chinh)) {
      filtered[0] = { ...filtered[0], la_nganh_chinh: true };
    }
    onChange({ ...dossier, nganh_nghe: filtered });
  };

  const addThanhVien = (loai: 'CA_NHAN' | 'TO_CHUC') => {
    const currentSum = dossier.thanh_vien.reduce((s, t) => s + (Number(t.so_von_gop) || 0), 0);
    const remaining = Math.max(0, (dossier.von.von_dieu_le || 0) - currentSum);
    const totalCap = dossier.von.von_dieu_le || 1;
    const tyLe = Math.round(((remaining / totalCap) * 100) * 100) / 100;
    const mg = dossier.von.menh_gia_co_phan || 10000;

    const newItem: ThanhVienItem = {
      id: makeId('tv'),
      loai_chu_the: loai,
      ho_ten: '',
      ngay_sinh: '',
      gioi_tinh: loai === 'CA_NHAN' ? 'Nam' : '',
      dan_toc: loai === 'CA_NHAN' ? 'Kinh' : '',
      quoc_tich: 'Việt Nam',
      so_dinh_danh: '',
      ngay_cap_giay_to: '',
      noi_cap_giay_to: loai === 'CA_NHAN' ? 'Bộ Công an' : 'Phòng Đăng ký kinh doanh',
      dia_chi_thuong_tru: '',
      dia_chi_lien_lac: '',
      nguoi_dai_dien_uy_quyen: '',
      so_dinh_danh_ndd_uq: '',
      chuc_vu_ndd_uq: '',
      so_von_gop: remaining,
      so_co_phan: mg > 0 ? Math.floor(remaining / mg) : 0,
      loai_co_phan: 'Cổ phần phổ thông',
      ty_le_gop_von: tyLe,
      loai_tai_san_gop: 'Đồng Việt Nam',
      thoi_han_gop: dossier.von.thoi_han_gop_von || 'Trong 90 ngày kể từ ngày cấp GCN ĐKDN',
      ghi_chu: '',
    };
    onChange({ ...dossier, thanh_vien: [...dossier.thanh_vien, newItem] });
  };

  const updateThanhVien = (id: string, patch: Partial<ThanhVienItem>) => {
    const totalCap = dossier.von.von_dieu_le || 0;
    const mg = dossier.von.menh_gia_co_phan || 10000;

    onChange({
      ...dossier,
      thanh_vien: dossier.thanh_vien.map((tv) => {
        if (tv.id !== id) return tv;
        const merged = { ...tv, ...patch };
        if ('so_von_gop' in patch && totalCap > 0) {
          const v = Number(patch.so_von_gop) || 0;
          merged.ty_le_gop_von = Math.round(((v / totalCap) * 100) * 100) / 100;
          merged.so_co_phan = mg > 0 ? Math.floor(v / mg) : 0;
        } else if ('ty_le_gop_von' in patch && totalCap > 0) {
          const pct = Number(patch.ty_le_gop_von) || 0;
          merged.so_von_gop = Math.round((totalCap * pct) / 100);
          merged.so_co_phan = mg > 0 ? Math.floor(merged.so_von_gop / mg) : 0;
        }
        return merged;
      }),
    });
  };

  const removeThanhVien = (id: string) => {
    onChange({ ...dossier, thanh_vien: dossier.thanh_vien.filter((tv) => tv.id !== id) });
  };

  const addNguoiDaiDienFromMember = () => {
    const tv = dossier.thanh_vien.find((t) => t.id === selectedMemberIdForRep);
    if (!tv) return;
    const isOrg = tv.loai_chu_the === 'TO_CHUC';
    const rep: NguoiDaiDienItem = {
      id: makeId('ndd'),
      lien_ket_thanh_vien_id: tv.id,
      ho_ten: isOrg ? tv.nguoi_dai_dien_uy_quyen : tv.ho_ten,
      chuc_danh: dossier.doanh_nghiep.loai_hinh === 'CO_PHAN' ? 'Giám đốc' : 'Giám đốc',
      gioi_tinh: tv.gioi_tinh === 'Nữ' ? 'Nữ' : 'Nam',
      ngay_sinh: tv.ngay_sinh,
      dan_toc: tv.dan_toc || 'Kinh',
      quoc_tich: tv.quoc_tich || 'Việt Nam',
      so_dinh_danh: isOrg ? tv.so_dinh_danh_ndd_uq : tv.so_dinh_danh,
      dia_chi_thuong_tru: tv.dia_chi_thuong_tru,
      dia_chi_lien_lac: tv.dia_chi_lien_lac || tv.dia_chi_thuong_tru,
      dien_thoai: dossier.doanh_nghiep.dien_thoai,
      email: dossier.doanh_nghiep.email,
    };
    onChange({ ...dossier, nguoi_dai_dien: [...dossier.nguoi_dai_dien, rep] });
    setSelectedMemberIdForRep('');
  };

  const addBlankNguoiDaiDien = () => {
    const rep: NguoiDaiDienItem = {
      id: makeId('ndd'),
      ho_ten: '',
      chuc_danh: 'Giám đốc',
      gioi_tinh: 'Nam',
      ngay_sinh: '',
      dan_toc: 'Kinh',
      quoc_tich: 'Việt Nam',
      so_dinh_danh: '',
      dia_chi_thuong_tru: '',
      dia_chi_lien_lac: '',
      dien_thoai: '',
      email: '',
    };
    onChange({ ...dossier, nguoi_dai_dien: [...dossier.nguoi_dai_dien, rep] });
  };

  const updateNguoiDaiDien = (id: string, patch: Partial<NguoiDaiDienItem>) => {
    onChange({
      ...dossier,
      nguoi_dai_dien: dossier.nguoi_dai_dien.map((r) => (r.id === id ? { ...r, ...patch } : r)),
    });
  };

  const syncBeneficialOwnersFromMembers = () => {
    const qualifying = dossier.thanh_vien.filter(
      (tv) => tv.loai_chu_the === 'CA_NHAN' && tv.ty_le_gop_von >= 25
    );
    const mapped: ChuSoHuuHuongLoiItem[] = qualifying.map((tv) => ({
      id: makeId('csh'),
      ho_ten: tv.ho_ten,
      ngay_sinh: tv.ngay_sinh,
      gioi_tinh: tv.gioi_tinh === 'Nữ' ? 'Nữ' : 'Nam',
      quoc_tich: tv.quoc_tich || 'Việt Nam',
      dan_toc: tv.dan_toc || 'Kinh',
      so_dinh_danh: tv.so_dinh_danh,
      ngay_cap_giay_to: tv.ngay_cap_giay_to || '',
      noi_cap_giay_to: tv.noi_cap_giay_to || '',
      dia_chi_lien_lac: tv.dia_chi_lien_lac || tv.dia_chi_thuong_tru,
      ty_le_so_huu_truc_tiep: tv.ty_le_gop_von,
      ty_le_so_huu_gian_tiep: 0,
      quyen_chi_phoi: 'Sở hữu trực tiếp từ 25% vốn điều lệ trở lên',
      kiem_soat_doanh_nghiep: '',
    }));
    onChange({ ...dossier, chu_so_huu_huong_loi: mapped });
  };

  const addBlankCSH = () => {
    const item: ChuSoHuuHuongLoiItem = {
      id: makeId('csh'),
      ho_ten: '',
      ngay_sinh: '',
      gioi_tinh: 'Nam',
      quoc_tich: 'Việt Nam',
      dan_toc: 'Kinh',
      so_dinh_danh: '',
      ngay_cap_giay_to: '',
      noi_cap_giay_to: '',
      dia_chi_lien_lac: '',
      ty_le_so_huu_truc_tiep: 0,
      ty_le_so_huu_gian_tiep: 0,
      quyen_chi_phoi: 'Có quyền chi phối việc bổ nhiệm, miễn nhiệm đa số thành viên HĐQT/HĐTV',
      kiem_soat_doanh_nghiep: '',
    };
    onChange({ ...dossier, chu_so_huu_huong_loi: [...dossier.chu_so_huu_huong_loi, item] });
  };

  const updateCSH = (id: string, patch: Partial<ChuSoHuuHuongLoiItem>) => {
    onChange({
      ...dossier,
      chu_so_huu_huong_loi: dossier.chu_so_huu_huong_loi.map((c) =>
        c.id === id ? { ...c, ...patch } : c
      ),
    });
  };

  const tongVonGop = dossier.thanh_vien.reduce((sum, tv) => sum + (Number(tv.so_von_gop) || 0), 0);
  const tongTyLe = dossier.thanh_vien.reduce((sum, tv) => sum + (Number(tv.ty_le_gop_von) || 0), 0);
  const khopVon =
    dossier.von.von_dieu_le > 0 &&
    Math.abs(tongVonGop - dossier.von.von_dieu_le) === 0 &&
    Math.abs(tongTyLe - 100) <= 0.01;

  const currentTabIndex = TABS.findIndex((t) => t.key === activeTab);

  return (
    <div className="space-y-6">
      {/* Thanh điều hướng 8 bước / tab theo mục 4 */}
      <div className="border-b border-slate-200 bg-white">
        <div className="flex items-center overflow-x-auto px-4">
          {TABS.map((tab) => {
            const isActive = activeTab === tab.key;
            const counts = errorsByTab[tab.key];
            return (
              <button
                key={tab.key}
                type="button"
                onClick={() => onTabChange(tab.key)}
                className={`relative flex items-center gap-1.5 border-b-2 px-3.5 py-3 text-sm font-medium whitespace-nowrap shrink-0 transition-colors cursor-pointer ${
                  isActive
                    ? 'border-[#1E3A5F] text-[#1E3A5F]'
                    : 'border-transparent text-slate-600 hover:text-slate-900'
                }`}
              >
                <span className="font-mono text-xs text-slate-400">{tab.step}.</span>
                <span>{tab.label}</span>
                {counts?.loi ? (
                  <span className="font-mono text-xs font-semibold text-red-700 tabular-nums">
                    ({counts.loi})
                  </span>
                ) : counts?.canhBao ? (
                  <span className="font-mono text-xs font-semibold text-amber-700 tabular-nums">
                    ({counts.canhBao})
                  </span>
                ) : null}
              </button>
            );
          })}
        </div>
      </div>

      {/* Khối thông báo kiểm tra hợp lệ cho tab đang mở */}
      {tabIssues.length > 0 && (
        <div className="rounded-lg border border-amber-200 bg-amber-50/60 px-4 py-3 space-y-1.5">
          {tabIssues.map((issue, idx) => (
            <div key={idx} className="flex items-start gap-2 text-sm">
              {issue.muc_do === 'LOI' ? (
                <AlertCircle className="h-4 w-4 text-red-700 shrink-0 mt-0.5" />
              ) : (
                <AlertTriangle className="h-4 w-4 text-amber-700 shrink-0 mt-0.5" />
              )}
              <span className={issue.muc_do === 'LOI' ? 'text-red-900' : 'text-amber-900'}>
                <strong className="font-semibold">
                  {issue.muc_do === 'LOI' ? 'Lỗi nghiệp vụ: ' : 'Cảnh báo: '}
                </strong>
                {issue.noi_dung}
              </span>
            </div>
          ))}
        </div>
      )}

      {/* Nội dung từng tab */}
      <div className="rounded-lg border border-slate-200 bg-white p-6">
        {/* TAB A: THÔNG TIN DOANH NGHIỆP */}
        {activeTab === 'doanh_nghiep' && (
          <div className="space-y-6">
            <div>
              <h2 className="text-lg font-semibold text-slate-900">
                a. Thông tin chung về doanh nghiệp
              </h2>
              <p className="mt-1 text-sm text-slate-500">
                Nhập một lần để tự động đồng bộ vào Giấy đề nghị, Điều lệ, Danh sách thành viên và toàn bộ hồ sơ.
              </p>
            </div>

            <div className="grid grid-cols-1 gap-5 md:grid-cols-2">
              <div>
                <label className={labelCls}>Loại hình doanh nghiệp *</label>
                <select
                  className={inputCls}
                  value={dossier.doanh_nghiep.loai_hinh}
                  onChange={(e) => updateDN('loai_hinh', e.target.value as LoaiHinhDoanhNghiep)}
                >
                  {(Object.keys(TEN_LOAI_HINH) as LoaiHinhDoanhNghiep[]).map((k) => (
                    <option key={k} value={k}>
                      {TEN_LOAI_HINH[k]}
                    </option>
                  ))}
                </select>
              </div>

              <div>
                <label className={labelCls}>Thể loại & Nghiệp vụ hồ sơ</label>
                <select
                  className={inputCls}
                  value={dossier.doanh_nghiep.loai_ho_so}
                  onChange={(e) => updateDN('loai_ho_so', e.target.value as LoaiHoSo)}
                >
                  {DANH_SACH_THE_LOAI.map((theLoai, idx) => (
                    <optgroup key={theLoai} label={`${idx + 1}. ${TEN_THE_LOAI_HO_SO[theLoai]}`}>
                      {LOAI_HO_SO_THEO_THE_LOAI[theLoai].map((nv) => (
                        <option key={nv} value={nv}>
                          {TEN_LOAI_HO_SO[nv]}
                        </option>
                      ))}
                    </optgroup>
                  ))}
                </select>
                {dossier.doanh_nghiep.loai_ho_so === 'SAU_THANH_LAP' && (
                  <p className="mt-1.5 text-xs text-slate-600">
                    Điền chi tiết họp, số hiệu văn bản và xác nhận góp vốn tại{' '}
                    <button
                      type="button"
                      onClick={() => onTabChange('sau_thanh_lap')}
                      className="font-medium text-[#1E3A5F] hover:underline cursor-pointer"
                    >
                      Tab i. Nội bộ sau TL
                    </button>
                    .
                  </p>
                )}
              </div>

              <div className="md:col-span-2">
                <label className={labelCls}>
                  Mã số doanh nghiệp / Mã số thuế (dùng cho hồ sơ thay đổi, giải thể, Mẫu 56 Hải quan...)
                </label>
                <input
                  type="text"
                  className={`${inputCls} font-mono tabular-nums`}
                  placeholder="VD: 0316048801 (để trống nếu thành lập mới chưa có MST)"
                  value={dossier.doanh_nghiep.ma_so_doanh_nghiep}
                  onChange={(e) => updateDN('ma_so_doanh_nghiep', e.target.value)}
                />
              </div>

              <div className="md:col-span-2">
                <label className={labelCls}>Tên doanh nghiệp viết bằng tiếng Việt *</label>
                <input
                  type="text"
                  className={inputCls}
                  placeholder="VD: CÔNG TY TNHH GIẢI PHÁP CÔNG NGHỆ AN PHÁT"
                  value={dossier.doanh_nghiep.ten_cong_ty}
                  onChange={(e) => updateDN('ten_cong_ty', e.target.value)}
                />
                {dossier.doanh_nghiep.ten_cong_ty.trim() && (
                  <p className="mt-1.5 text-xs text-slate-500">
                    Hiển thị IN HOA trên văn bản:{' '}
                    <span className="font-semibold text-slate-800">
                      {toVietnameseUpper(dossier.doanh_nghiep.ten_cong_ty)}
                    </span>
                  </p>
                )}
              </div>

              <div>
                <label className={labelCls}>Tên doanh nghiệp viết bằng tiếng nước ngoài</label>
                <input
                  type="text"
                  className={inputCls}
                  placeholder="VD: AN PHAT TECHNOLOGY SOLUTIONS CO., LTD"
                  value={dossier.doanh_nghiep.ten_nuoc_ngoai}
                  onChange={(e) => updateDN('ten_nuoc_ngoai', e.target.value)}
                />
              </div>

              <div>
                <label className={labelCls}>Tên viết tắt (dùng đặt tên file xuất tự động)</label>
                <input
                  type="text"
                  className={inputCls}
                  placeholder="VD: ANPHAT_TECH"
                  value={dossier.doanh_nghiep.ten_viet_tat}
                  onChange={(e) => updateDN('ten_viet_tat', e.target.value)}
                />
                <p className="mt-1 text-xs text-slate-500 font-mono">
                  Tên file mẫu: {sanitizeFilePrefix(dossier.doanh_nghiep.ten_viet_tat || dossier.doanh_nghiep.ten_cong_ty)}_GiayDeNghi.docx
                </p>
              </div>
            </div>

            <div className="border-t border-slate-200 pt-5 space-y-4">
              <h3 className="text-sm font-semibold text-slate-900">
                Địa chỉ trụ sở chính (theo đơn vị hành chính hiện hành)
              </h3>
              <div className="grid grid-cols-1 gap-4 md:grid-cols-3">
                <div>
                  <label className={labelCls}>Tỉnh / Thành phố *</label>
                  <select
                    className={inputCls}
                    value={dossier.doanh_nghiep.tinh_thanh_pho}
                    onChange={(e) => updateDN('tinh_thanh_pho', e.target.value)}
                  >
                    {TINH_THANH_PHO_VN.map((tinh) => (
                      <option key={tinh} value={tinh}>
                        {tinh}
                      </option>
                    ))}
                  </select>
                </div>
                <div>
                  <label className={labelCls}>Xã / Phường / Đặc khu *</label>
                  <WardCombobox
                    province={dossier.doanh_nghiep.tinh_thanh_pho}
                    value={dossier.doanh_nghiep.xa_phuong}
                    onChange={(val) => updateDN('xa_phuong', val)}
                  />
                </div>
                <div>
                  <label className={labelCls}>Số nhà, đường / phố / thôn *</label>
                  <input
                    type="text"
                    className={inputCls}
                    placeholder="VD: Số 18 Phố Lý Thường Kiệt"
                    value={dossier.doanh_nghiep.so_nha_duong}
                    onChange={(e) => updateDN('so_nha_duong', e.target.value)}
                  />
                </div>
              </div>
              <p className="text-xs text-slate-600">
                Địa chỉ ghép hoàn chỉnh:{' '}
                <span className="font-medium text-slate-900">
                  {ghepDiaChiTruSo(
                    dossier.doanh_nghiep.so_nha_duong,
                    dossier.doanh_nghiep.xa_phuong,
                    dossier.doanh_nghiep.tinh_thanh_pho
                  )}
                </span>
              </p>

              <div className="grid grid-cols-1 gap-4 md:grid-cols-3 pt-2">
                <div>
                  <label className={labelCls}>Điện thoại *</label>
                  <input
                    type="text"
                    className={`${inputCls} font-mono tabular-nums`}
                    placeholder="0912345678"
                    value={dossier.doanh_nghiep.dien_thoai}
                    onChange={(e) => updateDN('dien_thoai', e.target.value)}
                  />
                  {dossier.doanh_nghiep.dien_thoai && !isValidVietnamPhone(dossier.doanh_nghiep.dien_thoai) && (
                    <p className="mt-1 text-xs text-red-700">Số điện thoại chưa đúng định dạng 10–11 số.</p>
                  )}
                </div>
                <div>
                  <label className={labelCls}>Email</label>
                  <input
                    type="email"
                    className={inputCls}
                    placeholder="lienhe@congty.vn"
                    value={dossier.doanh_nghiep.email}
                    onChange={(e) => updateDN('email', e.target.value)}
                  />
                  {dossier.doanh_nghiep.email && !isValidEmail(dossier.doanh_nghiep.email) && (
                    <p className="mt-1 text-xs text-red-700">Định dạng email không hợp lệ.</p>
                  )}
                </div>
                <div>
                  <label className={labelCls}>Website</label>
                  <input
                    type="text"
                    className={inputCls}
                    placeholder="https://congty.vn"
                    value={dossier.doanh_nghiep.website}
                    onChange={(e) => updateDN('website', e.target.value)}
                  />
                </div>
              </div>
            </div>

            <div className="border-t border-slate-200 pt-5 grid grid-cols-1 gap-4 md:grid-cols-3">
              <div className="md:col-span-2">
                <label className={labelCls}>Cơ quan tiếp nhận hồ sơ</label>
                <input
                  type="text"
                  className={inputCls}
                  value={dossier.doanh_nghiep.co_quan_tiep_nhan}
                  onChange={(e) => updateDN('co_quan_tiep_nhan', e.target.value)}
                />
              </div>
              <div>
                <label className={labelCls}>Địa danh nơi ký</label>
                <input
                  type="text"
                  className={inputCls}
                  value={dossier.doanh_nghiep.noi_ky}
                  onChange={(e) => updateDN('noi_ky', e.target.value)}
                />
              </div>
              <div>
                <div className="mb-1.5 flex items-center justify-between gap-2">
                  <label className="text-xs font-medium text-slate-700">
                    Ngày ký hồ sơ
                  </label>
                  <div className="flex items-center gap-2 text-xs">
                    <button
                      type="button"
                      onClick={() => updateDN('ngay_ky', '')}
                      className={`whitespace-nowrap cursor-pointer ${
                        dossier.doanh_nghiep.ngay_ky === ''
                          ? 'font-semibold text-[#1E3A5F]'
                          : 'text-slate-500 hover:text-slate-900'
                      }`}
                    >
                      Bỏ trống
                    </button>
                    <span className="text-slate-300" aria-hidden="true">·</span>
                    <button
                      type="button"
                      onClick={() => updateDN('ngay_ky', String(new Date().getFullYear()))}
                      className={`whitespace-nowrap cursor-pointer ${
                        /^\d{4}$/.test(dossier.doanh_nghiep.ngay_ky)
                          ? 'font-semibold text-[#1E3A5F]'
                          : 'text-slate-500 hover:text-slate-900'
                      }`}
                    >
                      Chỉ giữ năm
                    </button>
                    <span className="text-slate-300" aria-hidden="true">·</span>
                    <button
                      type="button"
                      onClick={() => updateDN('ngay_ky', new Date().toISOString().slice(0, 10))}
                      className="whitespace-nowrap text-slate-500 hover:text-slate-900 cursor-pointer"
                    >
                      Hôm nay
                    </button>
                  </div>
                </div>
                <input
                  type="date"
                  className={`${inputCls} font-mono tabular-nums`}
                  value={
                    /^\d{4}-\d{2}-\d{2}$/.test(dossier.doanh_nghiep.ngay_ky)
                      ? dossier.doanh_nghiep.ngay_ky
                      : ''
                  }
                  onChange={(e) => updateDN('ngay_ky', e.target.value)}
                />
                <p className="mt-1 text-xs text-slate-500">
                  Định dạng văn bản: {formatVietnameseDateLong(dossier.doanh_nghiep.ngay_ky)}
                </p>
              </div>
              <div className="md:col-span-2">
                <label className={labelCls}>Ghi chú nội bộ (chỉ lưu trên máy, không in ra hồ sơ)</label>
                <input
                  type="text"
                  className={inputCls}
                  placeholder="VD: Khách cần nộp gấp trước thứ Sáu, đã đối chiếu CCCD bản gốc"
                  value={dossier.ghi_chu_noi_bo}
                  onChange={(e) => onChange({ ...dossier, ghi_chu_noi_bo: e.target.value })}
                />
              </div>
            </div>
          </div>
        )}

        {/* TAB B: NGÀNH NGHỀ KINH DOANH */}
        {activeTab === 'nganh_nghe' && (
          <div className="space-y-5">
            <div className="flex flex-wrap items-start justify-between gap-4">
              <div>
                <h2 className="text-lg font-semibold text-slate-900">
                  b. Ngành, nghề kinh doanh (QĐ 36/2025/QĐ-TTg — VSIC cấp 4)
                </h2>
                <p className="mt-1 text-sm text-slate-500">
                  Tra cứu theo mã 4 chữ số, nạp danh mục toàn văn Phụ lục QĐ 36/2025/QĐ-TTg từ Excel và chọn duy nhất 01 ngành chính.
                </p>
              </div>
              <button
                type="button"
                onClick={() => addNganhNghe('', '', '')}
                className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3.5 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap shrink-0 cursor-pointer"
              >
                <Plus className="h-3.5 w-3.5" />
                Thêm dòng nhập tay
              </button>
            </div>

            {/* Khu vực nạp danh mục mã ngành & nhập ngành bằng file Excel (100% cục bộ) */}
            <div className="rounded-md border border-slate-200 bg-slate-50/70 px-4 py-3.5 space-y-3">
              <div className="flex flex-wrap items-center justify-between gap-3">
                <div className="flex items-center gap-2 text-xs text-slate-600 min-w-0">
                  <FileSpreadsheet className="h-4 w-4 text-[#1E3A5F] shrink-0" />
                  <span className="truncate font-medium text-slate-800">{vsicCatalogSource}</span>
                  <span aria-hidden="true" className="text-slate-300">·</span>
                  <span className="font-mono tabular-nums whitespace-nowrap">
                    {vsicCatalog.length} mã ngành cấp 4
                  </span>
                </div>

                <div className="flex flex-wrap items-center gap-2">
                  <input
                    ref={catalogFileInputRef}
                    type="file"
                    accept=".xlsx,.xls,.csv"
                    className="hidden"
                    onChange={handleImportCatalogExcel}
                  />
                  <input
                    ref={dossierExcelInputRef}
                    type="file"
                    accept=".xlsx,.xls,.csv"
                    className="hidden"
                    onChange={handleImportDossierIndustriesExcel}
                  />

                  <button
                    type="button"
                    disabled={importingExcel}
                    onClick={() => catalogFileInputRef.current?.click()}
                    className="inline-flex items-center gap-1.5 rounded-md bg-[#1E3A5F] px-3 py-1.5 text-xs font-medium text-white hover:bg-[#162C49] disabled:opacity-60 whitespace-nowrap shrink-0 cursor-pointer"
                  >
                    <Upload className="h-3.5 w-3.5" />
                    Nạp danh mục từ Excel
                  </button>

                  <button
                    type="button"
                    disabled={importingExcel}
                    onClick={() => dossierExcelInputRef.current?.click()}
                    className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-60 whitespace-nowrap shrink-0 cursor-pointer"
                  >
                    <FileSpreadsheet className="h-3.5 w-3.5" />
                    Nhập ngành vào hồ sơ
                  </button>

                  <button
                    type="button"
                    onClick={() => downloadVsicExcelTemplate(vsicCatalog)}
                    className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap shrink-0 cursor-pointer"
                  >
                    <Download className="h-3.5 w-3.5" />
                    Tải Excel mẫu
                  </button>

                  {isCustomVsicCatalog && (
                    <button
                      type="button"
                      onClick={() => {
                        setExcelError(null);
                        setExcelNotice('Đã khôi phục danh mục mặc định QĐ 36/2025/QĐ-TTg.');
                        void onResetVsicCatalog();
                      }}
                      className="inline-flex items-center gap-1 px-2 py-1.5 text-xs font-medium text-slate-500 hover:text-slate-900 whitespace-nowrap shrink-0 cursor-pointer"
                    >
                      <RotateCcw className="h-3.5 w-3.5" />
                      Khôi phục mặc định
                    </button>
                  )}
                </div>
              </div>

              <p className="text-xs text-slate-500 leading-relaxed">
                Hỗ trợ file <span className="font-mono">.xlsx, .xls, .csv</span> theo dạng 2–3 cột (<span className="font-medium text-slate-700">Mã ngành · Tên ngành · Chi tiết</span>) hoặc bảng đa cấp Phụ lục I QĐ 36/2025/QĐ-TTg (<span className="font-medium text-slate-700">Cấp 4 · Cấp 5 · Tên ngành</span>). File được đọc trực tiếp trên máy này.
              </p>

              {excelNotice && (
                <div className="flex items-center gap-1.5 text-xs font-medium text-emerald-800">
                  <CheckCircle2 className="h-3.5 w-3.5 text-emerald-700 shrink-0" />
                  <span>{excelNotice}</span>
                </div>
              )}

              {excelError && (
                <div className="flex items-center gap-1.5 text-xs font-medium text-red-800">
                  <AlertCircle className="h-3.5 w-3.5 text-red-700 shrink-0" />
                  <span>{excelError}</span>
                </div>
              )}
            </div>

            {/* Thanh tìm mã ngành VSIC */}
            <div className="space-y-2.5">
              <div className="relative">
                <Search className="pointer-events-none absolute left-3 top-2.5 h-4 w-4 text-slate-400" />
                <input
                  type="text"
                  className={`${inputCls} pl-9`}
                  placeholder="Gõ mã ngành (VD: 6219, 4773, 6810) hoặc từ khóa không dấu / có dấu (VD: lap trinh, ban le, thuc pham)..."
                  value={vsicQuery}
                  onChange={(e) => setVsicQuery(e.target.value)}
                />
              </div>
              <div className="max-h-56 overflow-y-auto rounded-md border border-slate-200 divide-y divide-slate-100">
                {vsicMatches.length === 0 ? (
                  <p className="px-3.5 py-3 text-sm text-slate-500">
                    Không tìm thấy mã ngành phù hợp trong danh mục đang nạp — bạn có thể nạp file Excel đầy đủ QĐ 36/2025/QĐ-TTg ở trên hoặc bấm "Thêm dòng nhập tay".
                  </p>
                ) : (
                  vsicMatches.map((item) => {
                    const alreadyAdded = dossier.nganh_nghe.some(
                      (n) => n.ma_nganh === item.ma_nganh
                    );
                    return (
                      <div
                        key={item.ma_nganh}
                        className="flex items-center justify-between gap-3 px-3.5 py-2 text-sm hover:bg-slate-50"
                      >
                        <div className="min-w-0">
                          <span className="font-mono font-semibold text-[#1E3A5F] tabular-nums mr-2.5">
                            {item.ma_nganh}
                          </span>
                          <span className="text-slate-800">{item.ten_nganh}</span>
                        </div>
                        <button
                          type="button"
                          disabled={alreadyAdded}
                          onClick={() =>
                            addNganhNghe(item.ma_nganh, item.ten_nganh, item.goi_y_chi_tiet || '')
                          }
                          className={`rounded-md px-3 py-1 text-xs font-medium whitespace-nowrap shrink-0 transition-colors ${
                            alreadyAdded
                              ? 'text-slate-400 cursor-default'
                              : 'bg-[#1E3A5F] text-white hover:bg-[#162C49] cursor-pointer'
                          }`}
                        >
                          {alreadyAdded ? 'Đã chọn' : 'Thêm'}
                        </button>
                      </div>
                    );
                  })
                )}
              </div>
            </div>

            {/* Bảng ngành nghề đã chọn */}
            <div className="overflow-x-auto rounded-md border border-slate-200">
              <table className="w-full text-left text-sm">
                <thead className="bg-slate-50 border-b border-slate-200 text-xs font-semibold text-slate-600">
                  <tr>
                    <th className="px-3 py-2.5 w-12 text-center">STT</th>
                    <th className="px-3 py-2.5 w-28">Mã ngành</th>
                    <th className="px-3 py-2.5">Tên ngành & Chi tiết ngành nghề</th>
                    <th className="px-3 py-2.5 w-28 text-center">Ngành chính</th>
                    <th className="px-3 py-2.5 w-16 text-center">Xóa</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-200">
                  {dossier.nganh_nghe.length === 0 ? (
                    <tr>
                      <td colSpan={5} className="px-4 py-8 text-center text-slate-500">
                        Chưa có ngành nghề nào. Hãy chọn từ danh mục tìm kiếm ở trên, nhập từ file Excel hoặc thêm dòng nhập tay.
                      </td>
                    </tr>
                  ) : (
                    dossier.nganh_nghe.map((item, idx) => {
                      const deprecatedMsg = MA_NGANH_BAI_BO_QD36[item.ma_nganh.trim()];
                      return (
                        <tr key={item.id} className="align-top">
                          <td className="px-3 py-3 text-center font-mono text-slate-500 tabular-nums">
                            {idx + 1}
                          </td>
                          <td className="px-3 py-2.5">
                            <input
                              type="text"
                              maxLength={5}
                              className={`${inputCls} font-mono tabular-nums text-center ${
                                deprecatedMsg ? 'border-amber-500 bg-amber-50/40' : ''
                              }`}
                              value={item.ma_nganh}
                              placeholder="6219"
                              onChange={(e) =>
                                updateNganhNghe(item.id, { ma_nganh: e.target.value })
                              }
                            />
                          </td>
                          <td className="px-3 py-2.5 space-y-2">
                            <input
                              type="text"
                              className={inputCls}
                              placeholder="Tên ngành theo Hệ thống ngành kinh tế Việt Nam (QĐ 36/2025/QĐ-TTg)"
                              value={item.ten_nganh}
                              onChange={(e) =>
                                updateNganhNghe(item.id, { ten_nganh: e.target.value })
                              }
                            />
                            <input
                              type="text"
                              className={`${inputCls} text-xs bg-slate-50/70`}
                              placeholder="Chi tiết ngành nghề (nếu cần ghi chú loại trừ / giới hạn phạm vi)..."
                              value={item.chi_tiet}
                              onChange={(e) =>
                                updateNganhNghe(item.id, { chi_tiet: e.target.value })
                              }
                            />
                            {deprecatedMsg && (
                              <p className="text-xs text-amber-800">{deprecatedMsg}</p>
                            )}
                          </td>
                          <td className="px-3 py-3 text-center">
                            <input
                              type="radio"
                              name="nganh_chinh_radio"
                              checked={item.la_nganh_chinh}
                              onChange={() =>
                                updateNganhNghe(item.id, { la_nganh_chinh: true })
                              }
                              className="h-4 w-4 accent-[#1E3A5F] cursor-pointer"
                              aria-label={`Chọn ${item.ma_nganh} làm ngành chính`}
                            />
                          </td>
                          <td className="px-3 py-3 text-center">
                            <button
                              type="button"
                              onClick={() => removeNganhNghe(item.id)}
                              className="p-1.5 text-slate-400 hover:text-red-700 cursor-pointer"
                              title="Xóa ngành này"
                            >
                              <Trash2 className="h-4 w-4" />
                            </button>
                          </td>
                        </tr>
                      );
                    })
                  )}
                </tbody>
              </table>
            </div>
          </div>
        )}

        {/* TAB C: VỐN ĐIỀU LỆ */}
        {activeTab === 'von' && (
          <div className="space-y-6">
            <div>
              <h2 className="text-lg font-semibold text-slate-900">
                c. Vốn điều lệ và phương thức góp vốn
              </h2>
              <p className="mt-1 text-sm text-slate-500">
                Hệ thống tự động định dạng số tiền, đọc thành chữ tiếng Việt và đối chiếu với danh sách thành viên / cổ đông.
              </p>
            </div>

            <div className="grid grid-cols-1 gap-5 md:grid-cols-2">
              <div className="md:col-span-2">
                <label className={labelCls}>Vốn điều lệ (VNĐ) *</label>
                <input
                  type="number"
                  min={0}
                  step={1000000}
                  className={`${inputCls} font-mono text-base font-semibold tabular-nums`}
                  value={dossier.von.von_dieu_le || ''}
                  onChange={(e) => updateVon('von_dieu_le', Number(e.target.value) || 0)}
                />
                <div className="mt-2 flex flex-wrap items-center gap-x-4 gap-y-1 text-sm text-slate-600">
                  <span>
                    Hiển thị số:{' '}
                    <strong className="font-mono text-slate-900 tabular-nums">
                      {formatVietnameseNumber(dossier.von.von_dieu_le)} VNĐ
                    </strong>
                  </span>
                  <span aria-hidden="true">·</span>
                  <span>
                    Bằng chữ:{' '}
                    <strong className="italic text-[#1E3A5F]">
                      {docSoTienBangChu(dossier.von.von_dieu_le)}
                    </strong>
                  </span>
                </div>
              </div>

              {dossier.doanh_nghiep.loai_hinh === 'CO_PHAN' && (
                <>
                  <div>
                    <label className={labelCls}>Mệnh giá cổ phần (VNĐ)</label>
                    <input
                      type="number"
                      min={1000}
                      step={1000}
                      className={`${inputCls} font-mono tabular-nums`}
                      value={dossier.von.menh_gia_co_phan}
                      onChange={(e) =>
                        updateVon('menh_gia_co_phan', Number(e.target.value) || 10000)
                      }
                    />
                  </div>
                  <div>
                    <label className={labelCls}>Tổng số cổ phần (tự động tính)</label>
                    <input
                      type="text"
                      readOnly
                      className={`${inputCls} bg-slate-50 font-mono tabular-nums`}
                      value={`${formatVietnameseNumber(dossier.von.tong_so_co_phan)} cổ phần`}
                    />
                  </div>
                </>
              )}

              <div>
                <label className={labelCls}>Phương thức góp vốn</label>
                <input
                  type="text"
                  className={inputCls}
                  value={dossier.von.phuong_thuc_gop_von}
                  onChange={(e) => updateVon('phuong_thuc_gop_von', e.target.value)}
                />
              </div>

              <div>
                <label className={labelCls}>Thời hạn góp đủ vốn</label>
                <input
                  type="text"
                  className={inputCls}
                  value={dossier.von.thoi_han_gop_von}
                  onChange={(e) => updateVon('thoi_han_gop_von', e.target.value)}
                />
              </div>
            </div>

            <div className="border-t border-slate-200 pt-5">
              <h3 className="text-sm font-semibold text-slate-900 mb-3">
                Nguồn vốn điều lệ (tùy chọn cho biểu mẫu chi tiết)
              </h3>
              <div className="grid grid-cols-1 gap-4 md:grid-cols-3">
                <div>
                  <label className={labelCls}>Vốn tư nhân (VNĐ)</label>
                  <input
                    type="number"
                    min={0}
                    className={`${inputCls} font-mono tabular-nums`}
                    value={dossier.von.nguon_von_tu_nhan}
                    onChange={(e) => updateVon('nguon_von_tu_nhan', Number(e.target.value) || 0)}
                  />
                </div>
                <div>
                  <label className={labelCls}>Vốn ngân sách nhà nước (VNĐ)</label>
                  <input
                    type="number"
                    min={0}
                    className={`${inputCls} font-mono tabular-nums`}
                    value={dossier.von.nguon_von_ngan_sach}
                    onChange={(e) => updateVon('nguon_von_ngan_sach', Number(e.target.value) || 0)}
                  />
                </div>
                <div>
                  <label className={labelCls}>Vốn nước ngoài (VNĐ)</label>
                  <input
                    type="number"
                    min={0}
                    className={`${inputCls} font-mono tabular-nums`}
                    value={dossier.von.nguon_von_nuoc_ngoai}
                    onChange={(e) => updateVon('nguon_von_nuoc_ngoai', Number(e.target.value) || 0)}
                  />
                </div>
              </div>
            </div>
          </div>
        )}

        {/* TAB D: THÀNH VIÊN / CỔ ĐÔNG / CHỦ SỞ HỮU */}
        {activeTab === 'thanh_vien' && (
          <div className="space-y-6">
            <div className="flex flex-wrap items-start justify-between gap-4">
              <div>
                <h2 className="text-lg font-semibold text-slate-900">
                  d. Thành viên góp vốn / Cổ đông sáng lập / Chủ sở hữu
                </h2>
                <p className="mt-1 text-sm text-slate-500">
                  Loại hình hiện tại: <strong className="text-slate-800">{TEN_LOAI_HINH[dossier.doanh_nghiep.loai_hinh]}</strong> · Hỗ trợ cả cá nhân (CCCD 12 số) và tổ chức (MSDN + người đại diện ủy quyền).
                </p>
              </div>
              <div className="flex items-center gap-2 shrink-0">
                <button
                  type="button"
                  onClick={() => addThanhVien('CA_NHAN')}
                  className="inline-flex items-center gap-1.5 rounded-md bg-[#1E3A5F] px-3.5 py-2 text-xs font-medium text-white hover:bg-[#162C49] whitespace-nowrap cursor-pointer"
                >
                  <UserPlus className="h-3.5 w-3.5" />
                  Thêm cá nhân
                </button>
                <button
                  type="button"
                  onClick={() => addThanhVien('TO_CHUC')}
                  className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3.5 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap cursor-pointer"
                >
                  <Building2 className="h-3.5 w-3.5" />
                  Thêm tổ chức
                </button>
              </div>
            </div>

            {/* Thanh tải mẫu & import Excel Thành viên / Cổ đông */}
            <div className="rounded-md border border-slate-200 bg-slate-50/80 p-3.5 space-y-2.5">
              <input
                ref={memberExcelInputRef}
                type="file"
                accept=".xlsx,.xls,.csv"
                className="hidden"
                onChange={handleImportMembersExcel}
              />
              <div className="flex flex-wrap items-center justify-between gap-2.5">
                <div className="min-w-0">
                  <p className="text-xs font-semibold text-slate-800 flex items-center gap-1.5">
                    <FileSpreadsheet className="h-4 w-4 text-emerald-700 shrink-0" />
                    Nhập nhanh Thành viên / Cổ đông từ Excel
                  </p>
                  <p className="text-[11px] text-slate-500 mt-0.5">
                    Tải file mẫu chuẩn (.xlsx), điền thông tin cá nhân/tổ chức và vốn góp rồi import trực tiếp vào danh sách.
                  </p>
                </div>
                <div className="flex flex-wrap items-center gap-2">
                  <select
                    value={memberImportMode}
                    onChange={(e) => setMemberImportMode(e.target.value as 'append' | 'replace')}
                    className="rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs text-slate-700 focus:border-[#1E3A5F] focus:outline-none focus:ring-1 focus:ring-[#1E3A5F]"
                    title="Chế độ nhập dữ liệu từ Excel"
                  >
                    <option value="append">Thêm vào danh sách</option>
                    <option value="replace">Thay thế danh sách hiện tại</option>
                  </select>
                  <button
                    type="button"
                    onClick={() =>
                      downloadMemberExcelTemplate({
                        isCoPhan: dossier.doanh_nghiep.loai_hinh === 'CO_PHAN',
                        defaultThoiHanGop: dossier.von.thoi_han_gop_von,
                      })
                    }
                    className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-100"
                  >
                    <Download className="h-3.5 w-3.5" />
                    Tải file mẫu Excel
                  </button>
                  <button
                    type="button"
                    disabled={importingMemberExcel}
                    onClick={() => memberExcelInputRef.current?.click()}
                    className="inline-flex items-center gap-1.5 rounded-md bg-emerald-700 px-3 py-1.5 text-xs font-medium text-white hover:bg-emerald-800 disabled:opacity-50"
                  >
                    <Upload className="h-3.5 w-3.5" />
                    {importingMemberExcel ? 'Đang nhập...' : 'Import Excel'}
                  </button>
                </div>
              </div>

              {memberExcelNotice && (
                <div className="flex items-start justify-between gap-2 rounded-md border border-emerald-200 bg-emerald-50 px-3 py-2 text-xs text-emerald-800">
                  <div className="flex items-start gap-2">
                    <CheckCircle2 className="h-4 w-4 text-emerald-600 shrink-0 mt-0.5" />
                    <span>{memberExcelNotice}</span>
                  </div>
                  <button
                    type="button"
                    onClick={() => setMemberExcelNotice(null)}
                    className="text-[11px] font-medium text-emerald-700 hover:underline shrink-0"
                  >
                    Đóng
                  </button>
                </div>
              )}

              {memberExcelWarnings.length > 0 && (
                <div className="rounded-md border border-amber-200 bg-amber-50 px-3 py-2 text-xs text-amber-800 space-y-1">
                  <div className="flex items-center justify-between gap-2">
                    <span className="font-semibold flex items-center gap-1.5">
                      <AlertTriangle className="h-3.5 w-3.5 text-amber-600 shrink-0" />
                      Lưu ý khi nhập dữ liệu ({memberExcelWarnings.length})
                    </span>
                    <button
                      type="button"
                      onClick={() => setMemberExcelWarnings([])}
                      className="text-[11px] font-medium text-amber-700 hover:underline shrink-0"
                    >
                      Đóng
                    </button>
                  </div>
                  <ul className="list-disc pl-4 space-y-0.5 text-[11px]">
                    {memberExcelWarnings.slice(0, 5).map((warn, idx) => (
                      <li key={idx}>{warn}</li>
                    ))}
                    {memberExcelWarnings.length > 5 && (
                      <li>... và {memberExcelWarnings.length - 5} lưu ý khác.</li>
                    )}
                  </ul>
                </div>
              )}

              {memberExcelError && (
                <div className="flex items-start justify-between gap-2 rounded-md border border-red-200 bg-red-50 px-3 py-2 text-xs text-red-700">
                  <div className="flex items-start gap-2">
                    <AlertCircle className="h-4 w-4 text-red-600 shrink-0 mt-0.5" />
                    <span>{memberExcelError}</span>
                  </div>
                  <button
                    type="button"
                    onClick={() => setMemberExcelError(null)}
                    className="text-[11px] font-medium text-red-700 hover:underline shrink-0"
                  >
                    Đóng
                  </button>
                </div>
              )}
            </div>

            {/* Thanh đối chiếu tổng vốn góp & tổng tỷ lệ % */}
            <div className="flex flex-wrap items-center justify-between gap-4 rounded-md border border-slate-200 bg-slate-50 px-4 py-3 text-sm">
              <div className="flex flex-wrap items-center gap-x-5 gap-y-1">
                <span>
                  Số lượng:{' '}
                  <strong className="font-mono tabular-nums text-slate-900">
                    {dossier.thanh_vien.length}
                  </strong>
                </span>
                <span aria-hidden="true" className="text-slate-300">|</span>
                <span>
                  Tổng vốn góp:{' '}
                  <strong className="font-mono tabular-nums text-slate-900">
                    {formatVietnameseNumber(tongVonGop)} / {formatVietnameseNumber(dossier.von.von_dieu_le)} VNĐ
                  </strong>
                </span>
                <span aria-hidden="true" className="text-slate-300">|</span>
                <span>
                  Tổng tỷ lệ:{' '}
                  <strong
                    className={`font-mono tabular-nums ${
                      Math.abs(tongTyLe - 100) <= 0.01 ? 'text-emerald-700' : 'text-red-700'
                    }`}
                  >
                    {formatVietnamesePercent(tongTyLe)}
                  </strong>
                </span>
              </div>
              <div className="flex items-center gap-1.5 text-xs font-medium">
                {khopVon ? (
                  <>
                    <CheckCircle2 className="h-4 w-4 text-emerald-700" />
                    <span className="text-emerald-800">Khớp 100% vốn điều lệ</span>
                  </>
                ) : (
                  <>
                    <AlertCircle className="h-4 w-4 text-red-700" />
                    <span className="text-red-800">Chưa khớp vốn điều lệ / tỷ lệ 100%</span>
                  </>
                )}
              </div>
            </div>

            {dossier.thanh_vien.length === 0 ? (
              <div className="rounded-md border border-dashed border-slate-300 py-10 text-center text-sm text-slate-500">
                Chưa có thành viên / cổ đông nào. Hãy bấm "Thêm cá nhân" hoặc "Thêm tổ chức" ở góc trên bên phải.
              </div>
            ) : (
              <div className="space-y-6 divide-y divide-slate-200">
                {dossier.thanh_vien.map((tv, idx) => {
                  const idInvalid =
                    tv.so_dinh_danh.trim() !== '' &&
                    (tv.loai_chu_the === 'CA_NHAN'
                      ? !isValidCCCD(tv.so_dinh_danh)
                      : !isValidMSDNT(tv.so_dinh_danh));
                  return (
                    <div key={tv.id} className={idx > 0 ? 'pt-6' : ''}>
                      <div className="mb-4 flex items-center justify-between gap-4">
                        <div className="flex items-center gap-2 text-sm font-semibold text-slate-900">
                          <span className="font-mono text-slate-400">#{idx + 1}</span>
                          <span>
                            {tv.ho_ten.trim()
                              ? toVietnameseUpper(tv.ho_ten)
                              : tv.loai_chu_the === 'CA_NHAN'
                              ? 'Thành viên cá nhân mới'
                              : 'Thành viên tổ chức mới'}
                          </span>
                          <span className="text-xs font-normal text-slate-500">
                            · {tv.loai_chu_the === 'CA_NHAN' ? 'Cá nhân' : 'Tổ chức'}
                          </span>
                        </div>
                        <button
                          type="button"
                          onClick={() => removeThanhVien(tv.id)}
                          className="inline-flex items-center gap-1 text-xs text-slate-500 hover:text-red-700 cursor-pointer"
                        >
                          <Trash2 className="h-3.5 w-3.5" />
                          Xóa
                        </button>
                      </div>

                      <div className="grid grid-cols-1 gap-4 md:grid-cols-3">
                        <div className="md:col-span-2">
                          <label className={labelCls}>
                            {tv.loai_chu_the === 'CA_NHAN' ? 'Họ và tên *' : 'Tên tổ chức *'}
                          </label>
                          <input
                            type="text"
                            className={inputCls}
                            placeholder={
                              tv.loai_chu_the === 'CA_NHAN'
                                ? 'VD: Nguyễn Văn An'
                                : 'VD: CÔNG TY CỔ PHẦN ĐẦU TƯ MINH ANH'
                            }
                            value={tv.ho_ten}
                            onChange={(e) => updateThanhVien(tv.id, { ho_ten: e.target.value })}
                          />
                        </div>

                        <div>
                          <label className={labelCls}>
                            {tv.loai_chu_the === 'CA_NHAN'
                              ? 'Số định danh cá nhân (12 số) *'
                              : 'Mã số doanh nghiệp / Quyết định TL *'}
                          </label>
                          <input
                            type="text"
                            className={`${inputCls} font-mono tabular-nums`}
                            placeholder={tv.loai_chu_the === 'CA_NHAN' ? '001090012345' : '0101234567'}
                            value={tv.so_dinh_danh}
                            onChange={(e) =>
                              updateThanhVien(tv.id, { so_dinh_danh: e.target.value })
                            }
                          />
                          {idInvalid && (
                            <p className="mt-1 text-xs text-red-700">
                              {tv.loai_chu_the === 'CA_NHAN'
                                ? 'Phải gồm đúng 12 chữ số.'
                                : 'Mã số doanh nghiệp gồm 10 hoặc 13 chữ số.'}
                            </p>
                          )}
                        </div>

                        {tv.loai_chu_the === 'CA_NHAN' ? (
                          <>
                            <div>
                              <label className={labelCls}>Ngày sinh</label>
                              <input
                                type="date"
                                className={`${inputCls} font-mono tabular-nums`}
                                value={tv.ngay_sinh}
                                onChange={(e) =>
                                  updateThanhVien(tv.id, { ngay_sinh: e.target.value })
                                }
                              />
                            </div>
                            <div>
                              <label className={labelCls}>Giới tính</label>
                              <select
                                className={inputCls}
                                value={tv.gioi_tinh}
                                onChange={(e) =>
                                  updateThanhVien(tv.id, {
                                    gioi_tinh: e.target.value as 'Nam' | 'Nữ',
                                  })
                                }
                              >
                                <option value="Nam">Nam</option>
                                <option value="Nữ">Nữ</option>
                              </select>
                            </div>
                            <div>
                              <label className={labelCls}>Quốc tịch</label>
                              <input
                                type="text"
                                className={inputCls}
                                value={tv.quoc_tich}
                                onChange={(e) =>
                                  updateThanhVien(tv.id, { quoc_tich: e.target.value })
                                }
                              />
                            </div>
                          </>
                        ) : (
                          <>
                            <div>
                              <label className={labelCls}>Người đại diện theo ủy quyền *</label>
                              <input
                                type="text"
                                className={inputCls}
                                placeholder="Họ tên người được tổ chức cử đại diện"
                                value={tv.nguoi_dai_dien_uy_quyen}
                                onChange={(e) =>
                                  updateThanhVien(tv.id, {
                                    nguoi_dai_dien_uy_quyen: e.target.value,
                                  })
                                }
                              />
                            </div>
                            <div>
                              <label className={labelCls}>Số định danh NĐD ủy quyền (12 số)</label>
                              <input
                                type="text"
                                className={`${inputCls} font-mono tabular-nums`}
                                value={tv.so_dinh_danh_ndd_uq}
                                onChange={(e) =>
                                  updateThanhVien(tv.id, { so_dinh_danh_ndd_uq: e.target.value })
                                }
                              />
                            </div>
                            <div>
                              <label className={labelCls}>Chức vụ NĐD ủy quyền</label>
                              <input
                                type="text"
                                className={inputCls}
                                placeholder="VD: Giám đốc"
                                value={tv.chuc_vu_ndd_uq}
                                onChange={(e) =>
                                  updateThanhVien(tv.id, { chuc_vu_ndd_uq: e.target.value })
                                }
                              />
                            </div>
                          </>
                        )}

                        <div className="md:col-span-3">
                          <StructuredAddressField
                            label={
                              tv.loai_chu_the === 'CA_NHAN'
                                ? 'Địa chỉ liên lạc (theo đơn vị hành chính hiện hành)'
                                : 'Địa chỉ trụ sở chính của tổ chức'
                            }
                            value={tv.dia_chi_lien_lac}
                            defaultProvince={dossier.doanh_nghiep.tinh_thanh_pho}
                            headquartersAddress={
                              dossier.doanh_nghiep.so_nha_duong || dossier.doanh_nghiep.xa_phuong
                                ? [
                                    dossier.doanh_nghiep.so_nha_duong,
                                    dossier.doanh_nghiep.xa_phuong,
                                    dossier.doanh_nghiep.tinh_thanh_pho,
                                  ]
                                    .filter(Boolean)
                                    .join(', ')
                                : ''
                            }
                            onChange={(val) =>
                              updateThanhVien(tv.id, {
                                dia_chi_lien_lac: val,
                                dia_chi_thuong_tru: tv.dia_chi_thuong_tru || val,
                              })
                            }
                          />
                        </div>

                        <div>
                          <label className={labelCls}>Số vốn góp (VNĐ) *</label>
                          <input
                            type="number"
                            min={0}
                            step={1000000}
                            className={`${inputCls} font-mono tabular-nums`}
                            value={tv.so_von_gop}
                            onChange={(e) =>
                              updateThanhVien(tv.id, { so_von_gop: Number(e.target.value) || 0 })
                            }
                          />
                        </div>

                        <div>
                          <label className={labelCls}>Tỷ lệ góp vốn (%)</label>
                          <input
                            type="number"
                            min={0}
                            max={100}
                            step={0.01}
                            className={`${inputCls} font-mono tabular-nums`}
                            value={tv.ty_le_gop_von}
                            onChange={(e) =>
                              updateThanhVien(tv.id, {
                                ty_le_gop_von: Number(e.target.value) || 0,
                              })
                            }
                          />
                        </div>

                        {dossier.doanh_nghiep.loai_hinh === 'CO_PHAN' ? (
                          <div>
                            <label className={labelCls}>Số cổ phần (phổ thông)</label>
                            <input
                              type="number"
                              min={0}
                              className={`${inputCls} font-mono tabular-nums`}
                              value={tv.so_co_phan}
                              onChange={(e) =>
                                updateThanhVien(tv.id, { so_co_phan: Number(e.target.value) || 0 })
                              }
                            />
                          </div>
                        ) : (
                          <div>
                            <label className={labelCls}>Loại tài sản góp vốn</label>
                            <input
                              type="text"
                              className={inputCls}
                              value={tv.loai_tai_san_gop}
                              onChange={(e) =>
                                updateThanhVien(tv.id, { loai_tai_san_gop: e.target.value })
                              }
                            />
                          </div>
                        )}

                        <div className="md:col-span-2">
                          <label className={labelCls}>Thời hạn góp vốn</label>
                          <input
                            type="text"
                            className={inputCls}
                            value={tv.thoi_han_gop}
                            onChange={(e) =>
                              updateThanhVien(tv.id, { thoi_han_gop: e.target.value })
                            }
                          />
                        </div>

                        <div>
                          <label className={labelCls}>Ghi chú</label>
                          <input
                            type="text"
                            className={inputCls}
                            value={tv.ghi_chu}
                            onChange={(e) => updateThanhVien(tv.id, { ghi_chu: e.target.value })}
                          />
                        </div>
                      </div>
                    </div>
                  );
                })}
              </div>
            )}
          </div>
        )}

        {/* TAB E: NGƯỜI ĐẠI DIỆN THEO PHÁP LUẬT */}
        {activeTab === 'nguoi_dai_dien' && (
          <div className="space-y-6">
            <div className="flex flex-wrap items-start justify-between gap-4">
              <div>
                <h2 className="text-lg font-semibold text-slate-900">
                  e. Người đại diện theo pháp luật
                </h2>
                <p className="mt-1 text-sm text-slate-500">
                  Có thể chọn trực tiếp từ danh sách thành viên để không phải nhập lại, hoặc thêm người đại diện mới (hỗ trợ nhiều người đại diện).
                </p>
              </div>
              <button
                type="button"
                onClick={addBlankNguoiDaiDien}
                className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3.5 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap shrink-0 cursor-pointer"
              >
                <Plus className="h-3.5 w-3.5" />
                Nhập người mới
              </button>
            </div>

            {/* Thanh tải mẫu & import Excel Người đại diện */}
            <div className="rounded-md border border-slate-200 bg-slate-50/80 p-3.5 space-y-2.5">
              <input
                ref={repExcelInputRef}
                type="file"
                accept=".xlsx,.xls,.csv"
                className="hidden"
                onChange={handleImportRepsExcel}
              />
              <div className="flex flex-wrap items-center justify-between gap-2.5">
                <div className="min-w-0">
                  <p className="text-xs font-semibold text-slate-800 flex items-center gap-1.5">
                    <FileSpreadsheet className="h-4 w-4 text-emerald-700 shrink-0" />
                    Nhập nhanh Người đại diện từ Excel
                  </p>
                  <p className="text-[11px] text-slate-500 mt-0.5">
                    Tải file mẫu chuẩn (.xlsx), điền thông tin cá nhân người đại diện theo pháp luật rồi import vào hệ thống.
                  </p>
                </div>
                <div className="flex flex-wrap items-center gap-2">
                  <select
                    value={repImportMode}
                    onChange={(e) => setRepImportMode(e.target.value as 'append' | 'replace')}
                    className="rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs text-slate-700 focus:border-[#1E3A5F] focus:outline-none focus:ring-1 focus:ring-[#1E3A5F]"
                    title="Chế độ nhập dữ liệu từ Excel"
                  >
                    <option value="append">Thêm vào danh sách</option>
                    <option value="replace">Thay thế danh sách hiện tại</option>
                  </select>
                  <button
                    type="button"
                    onClick={() => downloadRepresentativeExcelTemplate()}
                    className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-100"
                  >
                    <Download className="h-3.5 w-3.5" />
                    Tải file mẫu Excel
                  </button>
                  <button
                    type="button"
                    disabled={importingRepExcel}
                    onClick={() => repExcelInputRef.current?.click()}
                    className="inline-flex items-center gap-1.5 rounded-md bg-emerald-700 px-3 py-1.5 text-xs font-medium text-white hover:bg-emerald-800 disabled:opacity-50"
                  >
                    <Upload className="h-3.5 w-3.5" />
                    {importingRepExcel ? 'Đang nhập...' : 'Import Excel'}
                  </button>
                </div>
              </div>

              {repExcelNotice && (
                <div className="flex items-start justify-between gap-2 rounded-md border border-emerald-200 bg-emerald-50 px-3 py-2 text-xs text-emerald-800">
                  <div className="flex items-start gap-2">
                    <CheckCircle2 className="h-4 w-4 text-emerald-600 shrink-0 mt-0.5" />
                    <span>{repExcelNotice}</span>
                  </div>
                  <button
                    type="button"
                    onClick={() => setRepExcelNotice(null)}
                    className="text-[11px] font-medium text-emerald-700 hover:underline shrink-0"
                  >
                    Đóng
                  </button>
                </div>
              )}

              {repExcelWarnings.length > 0 && (
                <div className="rounded-md border border-amber-200 bg-amber-50 px-3 py-2 text-xs text-amber-800 space-y-1">
                  <div className="flex items-center justify-between gap-2">
                    <span className="font-semibold flex items-center gap-1.5">
                      <AlertTriangle className="h-3.5 w-3.5 text-amber-600 shrink-0" />
                      Lưu ý khi nhập dữ liệu ({repExcelWarnings.length})
                    </span>
                    <button
                      type="button"
                      onClick={() => setRepExcelWarnings([])}
                      className="text-[11px] font-medium text-amber-700 hover:underline shrink-0"
                    >
                      Đóng
                    </button>
                  </div>
                  <ul className="list-disc pl-4 space-y-0.5 text-[11px]">
                    {repExcelWarnings.slice(0, 5).map((warn, idx) => (
                      <li key={idx}>{warn}</li>
                    ))}
                    {repExcelWarnings.length > 5 && (
                      <li>... và {repExcelWarnings.length - 5} lưu ý khác.</li>
                    )}
                  </ul>
                </div>
              )}

              {repExcelError && (
                <div className="flex items-start justify-between gap-2 rounded-md border border-red-200 bg-red-50 px-3 py-2 text-xs text-red-700">
                  <div className="flex items-start gap-2">
                    <AlertCircle className="h-4 w-4 text-red-600 shrink-0 mt-0.5" />
                    <span>{repExcelError}</span>
                  </div>
                  <button
                    type="button"
                    onClick={() => setRepExcelError(null)}
                    className="text-[11px] font-medium text-red-700 hover:underline shrink-0"
                  >
                    Đóng
                  </button>
                </div>
              )}
            </div>

            {dossier.thanh_vien.length > 0 && (
              <div className="flex flex-wrap items-center gap-3 rounded-md border border-slate-200 bg-slate-50 p-3.5">
                <select
                  className="min-w-[260px] flex-1 rounded-md border border-slate-300 bg-white px-3 py-2 text-sm text-slate-900"
                  value={selectedMemberIdForRep}
                  onChange={(e) => setSelectedMemberIdForRep(e.target.value)}
                >
                  <option value="">-- Chọn từ danh sách thành viên / cổ đông --</option>
                  {dossier.thanh_vien.map((tv) => (
                    <option key={tv.id} value={tv.id}>
                      {tv.loai_chu_the === 'TO_CHUC'
                        ? `${tv.nguoi_dai_dien_uy_quyen || '(Chưa nhập NĐD UQ)'} (Đại diện ${tv.ho_ten})`
                        : `${tv.ho_ten || '(Chưa nhập tên)'} — ${tv.so_dinh_danh || 'Chưa có CCCD'}`}
                    </option>
                  ))}
                </select>
                <button
                  type="button"
                  disabled={!selectedMemberIdForRep}
                  onClick={addNguoiDaiDienFromMember}
                  className="inline-flex items-center gap-1.5 rounded-md bg-[#1E3A5F] px-4 py-2 text-xs font-medium text-white hover:bg-[#162C49] disabled:opacity-40 whitespace-nowrap cursor-pointer"
                >
                  <UserCheck className="h-3.5 w-3.5" />
                  Đưa vào Người đại diện PL
                </button>
              </div>
            )}

            {dossier.nguoi_dai_dien.length === 0 ? (
              <div className="rounded-md border border-dashed border-slate-300 py-10 text-center text-sm text-slate-500">
                Chưa có Người đại diện theo pháp luật. Hãy chọn từ danh sách thành viên ở trên hoặc bấm "Nhập người mới".
              </div>
            ) : (
              <div className="space-y-6 divide-y divide-slate-200">
                {dossier.nguoi_dai_dien.map((ndd, idx) => (
                  <div key={ndd.id} className={idx > 0 ? 'pt-6' : ''}>
                    <div className="mb-4 flex items-center justify-between">
                      <div className="text-sm font-semibold text-slate-900">
                        Người đại diện #{idx + 1}
                        {idx === 0 && (
                          <span className="ml-2 text-xs font-normal text-slate-500">
                            · Người ký chính trên Giấy đề nghị ĐKDN
                          </span>
                        )}
                      </div>
                      <button
                        type="button"
                        onClick={() =>
                          onChange({
                            ...dossier,
                            nguoi_dai_dien: dossier.nguoi_dai_dien.filter((r) => r.id !== ndd.id),
                          })
                        }
                        className="inline-flex items-center gap-1 text-xs text-slate-500 hover:text-red-700 cursor-pointer"
                      >
                        <Trash2 className="h-3.5 w-3.5" />
                        Xóa
                      </button>
                    </div>

                    <div className="grid grid-cols-1 gap-4 md:grid-cols-3">
                      <div>
                        <label className={labelCls}>Họ và tên *</label>
                        <input
                          type="text"
                          className={inputCls}
                          value={ndd.ho_ten}
                          onChange={(e) => updateNguoiDaiDien(ndd.id, { ho_ten: e.target.value })}
                        />
                      </div>
                      <div>
                        <label className={labelCls}>Chức danh *</label>
                        <input
                          type="text"
                          className={inputCls}
                          placeholder="Giám đốc / Tổng giám đốc / Chủ tịch HĐTV"
                          value={ndd.chuc_danh}
                          onChange={(e) =>
                            updateNguoiDaiDien(ndd.id, { chuc_danh: e.target.value })
                          }
                        />
                      </div>
                      <div>
                        <label className={labelCls}>Số định danh cá nhân (12 số) *</label>
                        <input
                          type="text"
                          className={`${inputCls} font-mono tabular-nums`}
                          value={ndd.so_dinh_danh}
                          onChange={(e) =>
                            updateNguoiDaiDien(ndd.id, { so_dinh_danh: e.target.value })
                          }
                        />
                      </div>
                      <div>
                        <label className={labelCls}>Ngày sinh</label>
                        <input
                          type="date"
                          className={`${inputCls} font-mono tabular-nums`}
                          value={ndd.ngay_sinh}
                          onChange={(e) =>
                            updateNguoiDaiDien(ndd.id, { ngay_sinh: e.target.value })
                          }
                        />
                      </div>
                      <div>
                        <label className={labelCls}>Giới tính</label>
                        <select
                          className={inputCls}
                          value={ndd.gioi_tinh}
                          onChange={(e) =>
                            updateNguoiDaiDien(ndd.id, {
                              gioi_tinh: e.target.value as 'Nam' | 'Nữ',
                            })
                          }
                        >
                          <option value="Nam">Nam</option>
                          <option value="Nữ">Nữ</option>
                        </select>
                      </div>
                      <div>
                        <label className={labelCls}>Quốc tịch</label>
                        <input
                          type="text"
                          className={inputCls}
                          value={ndd.quoc_tich}
                          onChange={(e) =>
                            updateNguoiDaiDien(ndd.id, { quoc_tich: e.target.value })
                          }
                        />
                      </div>
                      <div className="md:col-span-3">
                        <StructuredAddressField
                          label="Địa chỉ liên lạc"
                          value={ndd.dia_chi_lien_lac}
                          defaultProvince={dossier.doanh_nghiep.tinh_thanh_pho}
                          headquartersAddress={
                            dossier.doanh_nghiep.so_nha_duong || dossier.doanh_nghiep.xa_phuong
                              ? [
                                  dossier.doanh_nghiep.so_nha_duong,
                                  dossier.doanh_nghiep.xa_phuong,
                                  dossier.doanh_nghiep.tinh_thanh_pho,
                                ]
                                  .filter(Boolean)
                                  .join(', ')
                              : ''
                          }
                          onChange={(val) =>
                            updateNguoiDaiDien(ndd.id, { dia_chi_lien_lac: val })
                          }
                        />
                      </div>
                      <div>
                        <label className={labelCls}>Điện thoại</label>
                        <input
                          type="text"
                          className={`${inputCls} font-mono tabular-nums`}
                          value={ndd.dien_thoai}
                          onChange={(e) =>
                            updateNguoiDaiDien(ndd.id, { dien_thoai: e.target.value })
                          }
                        />
                      </div>
                      <div className="md:col-span-2">
                        <label className={labelCls}>Email</label>
                        <input
                          type="email"
                          className={inputCls}
                          value={ndd.email}
                          onChange={(e) => updateNguoiDaiDien(ndd.id, { email: e.target.value })}
                        />
                      </div>
                    </div>
                  </div>
                ))}
              </div>
            )}
          </div>
        )}

        {/* TAB F: CHỦ SỞ HỮU HƯỞNG LỢI */}
        {activeTab === 'chu_so_huu_huong_loi' && (
          <div className="space-y-6">
            <div className="flex flex-wrap items-start justify-between gap-4">
              <div>
                <h2 className="text-lg font-semibold text-slate-900">
                  f. Danh sách Chủ sở hữu hưởng lợi của doanh nghiệp
                </h2>
                <p className="mt-1 text-sm text-slate-500">
                  Cá nhân sở hữu trực tiếp hoặc gián tiếp từ 25% vốn điều lệ trở lên hoặc có quyền chi phối doanh nghiệp.
                </p>
              </div>
              <div className="flex items-center gap-2 shrink-0">
                <button
                  type="button"
                  onClick={syncBeneficialOwnersFromMembers}
                  className="inline-flex items-center gap-1.5 rounded-md bg-[#1E3A5F] px-3.5 py-2 text-xs font-medium text-white hover:bg-[#162C49] whitespace-nowrap cursor-pointer"
                >
                  Đồng bộ thành viên ≥ 25%
                </button>
                <button
                  type="button"
                  onClick={addBlankCSH}
                  className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3.5 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap cursor-pointer"
                >
                  <Plus className="h-3.5 w-3.5" />
                  Thêm cá nhân
                </button>
              </div>
            </div>

            {/* Thanh tải mẫu & import Excel Chủ sở hữu hưởng lợi */}
            <div className="rounded-md border border-slate-200 bg-slate-50/80 p-3.5 space-y-2.5">
              <input
                ref={cshExcelInputRef}
                type="file"
                accept=".xlsx,.xls,.csv"
                className="hidden"
                onChange={handleImportCshExcel}
              />
              <div className="flex flex-wrap items-center justify-between gap-2.5">
                <div className="min-w-0">
                  <p className="text-xs font-semibold text-slate-800 flex items-center gap-1.5">
                    <FileSpreadsheet className="h-4 w-4 text-emerald-700 shrink-0" />
                    Nhập nhanh Chủ sở hữu hưởng lợi từ Excel
                  </p>
                  <p className="text-[11px] text-slate-500 mt-0.5">
                    Tải file mẫu chuẩn (.xlsx), điền thông tin cá nhân & tỷ lệ sở hữu hưởng lợi rồi import vào hệ thống.
                  </p>
                </div>
                <div className="flex flex-wrap items-center gap-2">
                  <select
                    value={cshImportMode}
                    onChange={(e) => setCshImportMode(e.target.value as 'append' | 'replace')}
                    className="rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs text-slate-700 focus:border-[#1E3A5F] focus:outline-none focus:ring-1 focus:ring-[#1E3A5F]"
                    title="Chế độ nhập dữ liệu từ Excel"
                  >
                    <option value="append">Thêm vào danh sách</option>
                    <option value="replace">Thay thế danh sách hiện tại</option>
                  </select>
                  <button
                    type="button"
                    onClick={() => downloadBeneficialOwnerExcelTemplate()}
                    className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-100 cursor-pointer"
                  >
                    <Download className="h-3.5 w-3.5" />
                    Tải file mẫu Excel
                  </button>
                  <button
                    type="button"
                    disabled={importingCshExcel}
                    onClick={() => cshExcelInputRef.current?.click()}
                    className="inline-flex items-center gap-1.5 rounded-md bg-emerald-700 px-3 py-1.5 text-xs font-medium text-white hover:bg-emerald-800 disabled:opacity-50 cursor-pointer"
                  >
                    <Upload className="h-3.5 w-3.5" />
                    {importingCshExcel ? 'Đang nhập...' : 'Import Excel'}
                  </button>
                </div>
              </div>

              {cshExcelNotice && (
                <div className="flex items-start justify-between gap-2 rounded-md border border-emerald-200 bg-emerald-50 px-3 py-2 text-xs text-emerald-800">
                  <div className="flex items-start gap-2">
                    <CheckCircle2 className="h-4 w-4 text-emerald-600 shrink-0 mt-0.5" />
                    <span>{cshExcelNotice}</span>
                  </div>
                  <button
                    type="button"
                    onClick={() => setCshExcelNotice(null)}
                    className="text-[11px] font-medium text-emerald-700 hover:underline shrink-0"
                  >
                    Đóng
                  </button>
                </div>
              )}

              {cshExcelWarnings.length > 0 && (
                <div className="rounded-md border border-amber-200 bg-amber-50 px-3 py-2 text-xs text-amber-800 space-y-1">
                  <div className="flex items-center justify-between gap-2">
                    <span className="font-semibold flex items-center gap-1.5">
                      <AlertTriangle className="h-3.5 w-3.5 text-amber-600 shrink-0" />
                      Lưu ý khi nhập dữ liệu ({cshExcelWarnings.length})
                    </span>
                    <button
                      type="button"
                      onClick={() => setCshExcelWarnings([])}
                      className="text-[11px] font-medium text-amber-700 hover:underline shrink-0"
                    >
                      Đóng
                    </button>
                  </div>
                  <ul className="list-disc pl-4 space-y-0.5 text-[11px]">
                    {cshExcelWarnings.slice(0, 5).map((warn, idx) => (
                      <li key={idx}>{warn}</li>
                    ))}
                    {cshExcelWarnings.length > 5 && (
                      <li>... và {cshExcelWarnings.length - 5} lưu ý khác.</li>
                    )}
                  </ul>
                </div>
              )}

              {cshExcelError && (
                <div className="flex items-start justify-between gap-2 rounded-md border border-red-200 bg-red-50 px-3 py-2 text-xs text-red-700">
                  <div className="flex items-start gap-2">
                    <AlertCircle className="h-4 w-4 text-red-600 shrink-0 mt-0.5" />
                    <span>{cshExcelError}</span>
                  </div>
                  <button
                    type="button"
                    onClick={() => setCshExcelError(null)}
                    className="text-[11px] font-medium text-red-700 hover:underline shrink-0"
                  >
                    Đóng
                  </button>
                </div>
              )}
            </div>

            {dossier.chu_so_huu_huong_loi.length === 0 ? (
              <div className="rounded-md border border-dashed border-slate-300 py-10 text-center text-sm text-slate-500">
                Chưa có cá nhân chủ sở hữu hưởng lợi nào. Bấm "Đồng bộ thành viên ≥ 25%", "Thêm cá nhân" hoặc import từ file Excel theo mẫu.
              </div>
            ) : (
              <div className="space-y-6 divide-y divide-slate-200">
                {dossier.chu_so_huu_huong_loi.map((csh, idx) => (
                  <div key={csh.id} className={idx > 0 ? 'pt-6' : ''}>
                    <div className="mb-3 flex items-center justify-between">
                      <span className="text-sm font-semibold text-slate-900">
                        Chủ sở hữu hưởng lợi #{idx + 1}
                      </span>
                      <button
                        type="button"
                        onClick={() =>
                          onChange({
                            ...dossier,
                            chu_so_huu_huong_loi: dossier.chu_so_huu_huong_loi.filter(
                              (c) => c.id !== csh.id
                            ),
                          })
                        }
                        className="inline-flex items-center gap-1 text-xs text-slate-500 hover:text-red-700 cursor-pointer"
                      >
                        <Trash2 className="h-3.5 w-3.5" />
                        Xóa
                      </button>
                    </div>
                    <div className="grid grid-cols-1 gap-4 md:grid-cols-3">
                      <div>
                        <label className={labelCls}>Họ và tên *</label>
                        <input
                          type="text"
                          className={inputCls}
                          value={csh.ho_ten}
                          onChange={(e) => updateCSH(csh.id, { ho_ten: e.target.value })}
                        />
                      </div>
                      <div>
                        <label className={labelCls}>Ngày sinh</label>
                        <input
                          type="date"
                          className={`${inputCls} font-mono tabular-nums`}
                          value={csh.ngay_sinh}
                          onChange={(e) => updateCSH(csh.id, { ngay_sinh: e.target.value })}
                        />
                      </div>
                      <div>
                        <label className={labelCls}>Giới tính</label>
                        <select
                          className={inputCls}
                          value={csh.gioi_tinh}
                          onChange={(e) =>
                            updateCSH(csh.id, { gioi_tinh: e.target.value as 'Nam' | 'Nữ' })
                          }
                        >
                          <option value="Nam">Nam</option>
                          <option value="Nữ">Nữ</option>
                        </select>
                      </div>
                      <div>
                        <label className={labelCls}>Số CCCD / Giấy tờ pháp lý (Cột 5) *</label>
                        <input
                          type="text"
                          className={`${inputCls} font-mono tabular-nums`}
                          value={csh.so_dinh_danh}
                          onChange={(e) => updateCSH(csh.id, { so_dinh_danh: e.target.value })}
                        />
                      </div>
                      <div>
                        <label className={labelCls}>Ngày cấp giấy tờ (Cột 5)</label>
                        <input
                          type="date"
                          className={`${inputCls} font-mono tabular-nums`}
                          value={csh.ngay_cap_giay_to || ''}
                          onChange={(e) => updateCSH(csh.id, { ngay_cap_giay_to: e.target.value })}
                        />
                      </div>
                      <div>
                        <label className={labelCls}>Cơ quan cấp giấy tờ (Cột 5)</label>
                        <input
                          type="text"
                          className={inputCls}
                          placeholder="Cục Cảnh sát quản lý hành chính về trật tự xã hội"
                          value={csh.noi_cap_giay_to || ''}
                          onChange={(e) => updateCSH(csh.id, { noi_cap_giay_to: e.target.value })}
                        />
                      </div>
                      <div>
                        <label className={labelCls}>Quốc tịch</label>
                        <input
                          type="text"
                          className={inputCls}
                          value={csh.quoc_tich}
                          onChange={(e) => updateCSH(csh.id, { quoc_tich: e.target.value })}
                        />
                      </div>
                      <div>
                        <label className={labelCls}>Dân tộc</label>
                        <input
                          type="text"
                          className={inputCls}
                          value={csh.dan_toc}
                          onChange={(e) => updateCSH(csh.id, { dan_toc: e.target.value })}
                        />
                      </div>
                      <div className="grid grid-cols-2 gap-3">
                        <div>
                          <label className={labelCls}>Sở hữu trực tiếp (%)</label>
                          <input
                            type="number"
                            min={0}
                            max={100}
                            step={0.01}
                            className={`${inputCls} font-mono tabular-nums`}
                            value={csh.ty_le_so_huu_truc_tiep}
                            onChange={(e) =>
                              updateCSH(csh.id, {
                                ty_le_so_huu_truc_tiep: Number(e.target.value) || 0,
                              })
                            }
                          />
                        </div>
                        <div>
                          <label className={labelCls}>Sở hữu gián tiếp (%)</label>
                          <input
                            type="number"
                            min={0}
                            max={100}
                            step={0.01}
                            className={`${inputCls} font-mono tabular-nums`}
                            value={csh.ty_le_so_huu_gian_tiep}
                            onChange={(e) =>
                              updateCSH(csh.id, {
                                ty_le_so_huu_gian_tiep: Number(e.target.value) || 0,
                              })
                            }
                          />
                        </div>
                      </div>
                      <div className="md:col-span-3">
                        <StructuredAddressField
                          label="Địa chỉ liên lạc (Cột 8)"
                          value={csh.dia_chi_lien_lac}
                          defaultProvince={dossier.doanh_nghiep.tinh_thanh_pho}
                          headquartersAddress={
                            dossier.doanh_nghiep.so_nha_duong || dossier.doanh_nghiep.xa_phuong
                              ? [
                                  dossier.doanh_nghiep.so_nha_duong,
                                  dossier.doanh_nghiep.xa_phuong,
                                  dossier.doanh_nghiep.tinh_thanh_pho,
                                ]
                                  .filter(Boolean)
                                  .join(', ')
                              : ''
                          }
                          onChange={(val) => updateCSH(csh.id, { dia_chi_lien_lac: val })}
                        />
                      </div>
                      <div>
                        <label className={labelCls}>Nhóm quan hệ gia đình / hợp đồng (Cột 16)</label>
                        <input
                          type="text"
                          className={inputCls}
                          placeholder="Để trống nếu không áp dụng"
                          value={csh.nhom_quan_he || ''}
                          onChange={(e) => updateCSH(csh.id, { nhom_quan_he: e.target.value })}
                        />
                      </div>
                      <div>
                        <label className={labelCls}>Kiểm soát doanh nghiệp (Cột 17)</label>
                        <input
                          type="text"
                          className={inputCls}
                          placeholder="Để trống nếu xác định theo tỷ lệ vốn"
                          value={csh.kiem_soat_doanh_nghiep || ''}
                          onChange={(e) =>
                            updateCSH(csh.id, { kiem_soat_doanh_nghiep: e.target.value })
                          }
                        />
                      </div>
                      <div>
                        <label className={labelCls}>Người quản lý doanh nghiệp (Cột 18)</label>
                        <input
                          type="text"
                          className={inputCls}
                          placeholder="VD: Ngày bổ nhiệm hoặc chức danh (nếu có)"
                          value={csh.nguoi_quan_ly_dn || ''}
                          onChange={(e) => updateCSH(csh.id, { nguoi_quan_ly_dn: e.target.value })}
                        />
                      </div>
                      <div className="md:col-span-3">
                        <label className={labelCls}>Ghi chú tiêu chí xác định (dùng cho Sổ nội bộ)</label>
                        <input
                          type="text"
                          className={inputCls}
                          value={csh.quyen_chi_phoi}
                          onChange={(e) => updateCSH(csh.id, { quyen_chi_phoi: e.target.value })}
                        />
                      </div>
                    </div>
                  </div>
                ))}
              </div>
            )}
          </div>
        )}

        {/* TAB G: THUẾ, BHXH, KẾ TOÁN */}
        {activeTab === 'thue_ke_toan' && (
          <div className="space-y-6">
            <div>
              <h2 className="text-lg font-semibold text-slate-900">
                g. Thông tin đăng ký thuế, bảo hiểm xã hội và kế toán
              </h2>
              <p className="mt-1 text-sm text-slate-500">
                Các trường phục vụ phần Đăng ký thuế & Bảo hiểm xã hội trên Giấy đề nghị đăng ký doanh nghiệp.
              </p>
            </div>

            <div className="grid grid-cols-1 gap-4 md:grid-cols-2">
              <div>
                <label className={labelCls}>Hình thức hạch toán</label>
                <select
                  className={inputCls}
                  value={dossier.thue_ke_toan.hinh_thuc_hach_toan}
                  onChange={(e) =>
                    onChange({
                      ...dossier,
                      thue_ke_toan: {
                        ...dossier.thue_ke_toan,
                        hinh_thuc_hach_toan: e.target.value as
                          | 'Hạch toán độc lập'
                          | 'Hạch toán phụ thuộc',
                      },
                    })
                  }
                >
                  <option value="Hạch toán độc lập">Hạch toán độc lập</option>
                  <option value="Hạch toán phụ thuộc">Hạch toán phụ thuộc</option>
                </select>
              </div>
              <div>
                <label className={labelCls}>Phương pháp tính thuế GTGT</label>
                <select
                  className={inputCls}
                  value={dossier.thue_ke_toan.phuong_phap_tinh_thue_gtgt}
                  onChange={(e) =>
                    onChange({
                      ...dossier,
                      thue_ke_toan: {
                        ...dossier.thue_ke_toan,
                        phuong_phap_tinh_thue_gtgt: e.target.value as
                          | 'Khấu trừ'
                          | 'Trực tiếp trên GTGT'
                          | 'Trực tiếp trên doanh số'
                          | 'Không phải nộp thuế GTGT',
                      },
                    })
                  }
                >
                  <option value="Khấu trừ">Khấu trừ</option>
                  <option value="Trực tiếp trên GTGT">Trực tiếp trên GTGT</option>
                  <option value="Trực tiếp trên doanh số">Trực tiếp trên doanh số</option>
                  <option value="Không phải nộp thuế GTGT">Không phải nộp thuế GTGT</option>
                </select>
              </div>
              <div>
                <label className={labelCls}>Năm tài chính bắt đầu (ngày/tháng)</label>
                <input
                  type="text"
                  className={`${inputCls} font-mono tabular-nums`}
                  value={dossier.thue_ke_toan.nam_tai_chinh_tu}
                  onChange={(e) =>
                    onChange({
                      ...dossier,
                      thue_ke_toan: { ...dossier.thue_ke_toan, nam_tai_chinh_tu: e.target.value },
                    })
                  }
                />
              </div>
              <div>
                <label className={labelCls}>Năm tài chính kết thúc (ngày/tháng)</label>
                <input
                  type="text"
                  className={`${inputCls} font-mono tabular-nums`}
                  value={dossier.thue_ke_toan.nam_tai_chinh_den}
                  onChange={(e) =>
                    onChange({
                      ...dossier,
                      thue_ke_toan: { ...dossier.thue_ke_toan, nam_tai_chinh_den: e.target.value },
                    })
                  }
                />
              </div>
              <div>
                <label className={labelCls}>Tổng số lao động dự kiến</label>
                <input
                  type="number"
                  min={0}
                  className={`${inputCls} font-mono tabular-nums`}
                  value={dossier.thue_ke_toan.tong_so_lao_dong_du_kien}
                  onChange={(e) =>
                    onChange({
                      ...dossier,
                      thue_ke_toan: {
                        ...dossier.thue_ke_toan,
                        tong_so_lao_dong_du_kien: Number(e.target.value) || 0,
                      },
                    })
                  }
                />
              </div>
              <div>
                <label className={labelCls}>Phương thức đóng bảo hiểm xã hội</label>
                <select
                  className={inputCls}
                  value={dossier.thue_ke_toan.phuong_thuc_dong_bhxh}
                  onChange={(e) =>
                    onChange({
                      ...dossier,
                      thue_ke_toan: {
                        ...dossier.thue_ke_toan,
                        phuong_thuc_dong_bhxh: e.target.value as
                          | 'Hàng tháng'
                          | '3 tháng một lần'
                          | '6 tháng một lần',
                      },
                    })
                  }
                >
                  <option value="Hàng tháng">Hàng tháng</option>
                  <option value="3 tháng một lần">3 tháng một lần</option>
                  <option value="6 tháng một lần">6 tháng một lần</option>
                </select>
              </div>
              <div>
                <label className={labelCls}>Họ tên Kế toán trưởng / Phụ trách kế toán</label>
                <input
                  type="text"
                  className={inputCls}
                  value={dossier.thue_ke_toan.ho_ten_ke_toan_truong}
                  onChange={(e) =>
                    onChange({
                      ...dossier,
                      thue_ke_toan: {
                        ...dossier.thue_ke_toan,
                        ho_ten_ke_toan_truong: e.target.value,
                      },
                    })
                  }
                />
              </div>
              <div>
                <label className={labelCls}>Điện thoại kế toán</label>
                <input
                  type="text"
                  className={`${inputCls} font-mono tabular-nums`}
                  value={dossier.thue_ke_toan.dien_thoai_ke_toan}
                  onChange={(e) =>
                    onChange({
                      ...dossier,
                      thue_ke_toan: {
                        ...dossier.thue_ke_toan,
                        dien_thoai_ke_toan: e.target.value,
                      },
                    })
                  }
                />
              </div>
              <div className="md:col-span-2">
                <StructuredAddressField
                  label="Địa chỉ nhận thông báo thuế (để trống nếu trùng trụ sở chính)"
                  value={dossier.thue_ke_toan.dia_chi_nhan_thong_bao_thue}
                  defaultProvince={dossier.doanh_nghiep.tinh_thanh_pho}
                  placeholder="Để trống nếu trùng trụ sở chính hoặc chọn Tỉnh / Xã, Phường"
                  onChange={(val) =>
                    onChange({
                      ...dossier,
                      thue_ke_toan: {
                        ...dossier.thue_ke_toan,
                        dia_chi_nhan_thong_bao_thue: val,
                      },
                    })
                  }
                />
              </div>
              <div className="md:col-span-2 flex items-center gap-2.5 pt-1">
                <input
                  id="hddt_checkbox"
                  type="checkbox"
                  className="h-4 w-4 accent-[#1E3A5F]"
                  checked={dossier.thue_ke_toan.su_dung_hoa_don_dien_tu}
                  onChange={(e) =>
                    onChange({
                      ...dossier,
                      thue_ke_toan: {
                        ...dossier.thue_ke_toan,
                        su_dung_hoa_don_dien_tu: e.target.checked,
                      },
                    })
                  }
                />
                <label htmlFor="hddt_checkbox" className="text-sm text-slate-700 cursor-pointer">
                  Đăng ký sử dụng hóa đơn điện tử theo quy định hiện hành
                </label>
              </div>
            </div>
          </div>
        )}

        {/* TAB H: NGƯỜI NỘP HỒ SƠ / ỦY QUYỀN & TRƯỜNG TÙY BIẾN */}
        {activeTab === 'nguoi_nop' && (
          <div className="space-y-6">
            <div>
              <h2 className="text-lg font-semibold text-slate-900">
                h. Người nộp hồ sơ / Người được ủy quyền
              </h2>
              <p className="mt-1 text-sm text-slate-500">
                Điền thông tin chuyên viên / người được ủy quyền nộp hồ sơ tại Phòng Đăng ký kinh doanh.
              </p>
            </div>

            <div className="flex items-center gap-2.5">
              <input
                id="uy_quyen_checkbox"
                type="checkbox"
                className="h-4 w-4 accent-[#1E3A5F]"
                checked={dossier.nguoi_nop.la_nguoi_duoc_uy_quyen}
                onChange={(e) =>
                  onChange({
                    ...dossier,
                    nguoi_nop: {
                      ...dossier.nguoi_nop,
                      la_nguoi_duoc_uy_quyen: e.target.checked,
                    },
                  })
                }
              />
              <label htmlFor="uy_quyen_checkbox" className="text-sm font-medium text-slate-800 cursor-pointer">
                Nộp hồ sơ thông qua người được ủy quyền (kèm Giấy ủy quyền)
              </label>
            </div>

            <div className="grid grid-cols-1 gap-4 md:grid-cols-3">
              <div>
                <label className={labelCls}>Họ và tên người nộp / người được ủy quyền</label>
                <input
                  type="text"
                  className={inputCls}
                  value={dossier.nguoi_nop.ho_ten}
                  onChange={(e) =>
                    onChange({
                      ...dossier,
                      nguoi_nop: { ...dossier.nguoi_nop, ho_ten: e.target.value },
                    })
                  }
                />
              </div>
              <div>
                <label className={labelCls}>Số định danh cá nhân (12 số)</label>
                <input
                  type="text"
                  className={`${inputCls} font-mono tabular-nums`}
                  value={dossier.nguoi_nop.so_dinh_danh}
                  onChange={(e) =>
                    onChange({
                      ...dossier,
                      nguoi_nop: { ...dossier.nguoi_nop, so_dinh_danh: e.target.value },
                    })
                  }
                />
              </div>
              <div>
                <label className={labelCls}>Ngày sinh</label>
                <input
                  type="date"
                  className={`${inputCls} font-mono tabular-nums`}
                  value={dossier.nguoi_nop.ngay_sinh}
                  onChange={(e) =>
                    onChange({
                      ...dossier,
                      nguoi_nop: { ...dossier.nguoi_nop, ngay_sinh: e.target.value },
                    })
                  }
                />
              </div>
              <div>
                <label className={labelCls}>Điện thoại liên hệ</label>
                <input
                  type="text"
                  className={`${inputCls} font-mono tabular-nums`}
                  value={dossier.nguoi_nop.dien_thoai}
                  onChange={(e) =>
                    onChange({
                      ...dossier,
                      nguoi_nop: { ...dossier.nguoi_nop, dien_thoai: e.target.value },
                    })
                  }
                />
              </div>
              <div className="md:col-span-2">
                <label className={labelCls}>Email nhận thông báo kết quả</label>
                <input
                  type="email"
                  className={inputCls}
                  value={dossier.nguoi_nop.email}
                  onChange={(e) =>
                    onChange({
                      ...dossier,
                      nguoi_nop: { ...dossier.nguoi_nop, email: e.target.value },
                    })
                  }
                />
              </div>
              <div className="md:col-span-3">
                <StructuredAddressField
                  label="Địa chỉ liên lạc"
                  value={dossier.nguoi_nop.dia_chi_lien_lac}
                  defaultProvince={dossier.doanh_nghiep.tinh_thanh_pho}
                  headquartersAddress={
                    dossier.doanh_nghiep.so_nha_duong || dossier.doanh_nghiep.xa_phuong
                      ? [
                          dossier.doanh_nghiep.so_nha_duong,
                          dossier.doanh_nghiep.xa_phuong,
                          dossier.doanh_nghiep.tinh_thanh_pho,
                        ]
                          .filter(Boolean)
                          .join(', ')
                      : ''
                  }
                  onChange={(val) =>
                    onChange({
                      ...dossier,
                      nguoi_nop: { ...dossier.nguoi_nop, dia_chi_lien_lac: val },
                    })
                  }
                />
              </div>
              <div className="md:col-span-2">
                <label className={labelCls}>Phạm vi ủy quyền</label>
                <input
                  type="text"
                  className={inputCls}
                  value={dossier.nguoi_nop.pham_vi_uy_quyen}
                  onChange={(e) =>
                    onChange({
                      ...dossier,
                      nguoi_nop: { ...dossier.nguoi_nop, pham_vi_uy_quyen: e.target.value },
                    })
                  }
                />
              </div>
              <div>
                <label className={labelCls}>Thời hạn ủy quyền</label>
                <input
                  type="text"
                  className={inputCls}
                  value={dossier.nguoi_nop.thoi_han_uy_quyen}
                  onChange={(e) =>
                    onChange({
                      ...dossier,
                      nguoi_nop: { ...dossier.nguoi_nop, thoi_han_uy_quyen: e.target.value },
                    })
                  }
                />
              </div>
            </div>

            {/* Tự động sinh ô nhập cho các trường {{...}} tùy biến phát hiện từ file Word mẫu riêng */}
            {customDetectedFields.length > 0 && (
              <div className="border-t border-slate-200 pt-5 space-y-3">
                <div>
                  <h3 className="text-sm font-semibold text-slate-900">
                    Trường tùy biến tự động nhận diện từ file Word mẫu của bạn
                  </h3>
                  <p className="text-xs text-slate-500">
                    Các thẻ {`{{...}}`} này không thuộc danh mục chuẩn nhưng xuất hiện trong biểu mẫu đang có hiệu lực — nhập một lần để điền đồng bộ vào mọi file có dùng thẻ.
                  </p>
                </div>
                <div className="grid grid-cols-1 gap-4 md:grid-cols-2">
                  {customDetectedFields.map((fieldKey) => {
                    const CUSTOM_FIELD_HINTS: Record<string, { label: string; placeholder: string }> = {
                      co_quan_hai_quan: {
                        label: 'Cơ quan Hải quan tiếp nhận (Mẫu 56)',
                        placeholder: 'VD: Chi cục Hải quan khu vực II',
                      },
                      so_cong_van_hq: {
                        label: 'Số công văn gửi Hải quan (Mẫu 56)',
                        placeholder: 'VD: 01/2026/CV-DN hoặc để trống (....../......)',
                      },
                      ly_do_xac_nhan_hq: {
                        label: 'Lý do xác nhận hoàn thành nghĩa vụ thuế (Mẫu 56)',
                        placeholder: 'VD: để giải thể / đóng mã số thuế',
                      },
                      so_thong_bao_27: {
                        label: 'Số thông báo tạm ngừng (Mẫu 27)',
                        placeholder: 'VD: 01',
                      },
                      tam_ngung_tu_ngay: {
                        label: 'Tạm ngừng kinh doanh kể từ ngày (Mẫu 27)',
                        placeholder: 'VD: ngày 01 tháng 01 năm 2027',
                      },
                      tam_ngung_den_ngay: {
                        label: 'Tạm ngừng kinh doanh đến hết ngày (Mẫu 27)',
                        placeholder: 'VD: ngày 31 tháng 12 năm 2027',
                      },
                      ly_do_tam_ngung: {
                        label: 'Lý do tạm ngừng kinh doanh (Mẫu 27)',
                        placeholder: 'VD: kinh doanh không hiệu quả / tái cơ cấu hoạt động',
                      },
                    };
                    const hint = CUSTOM_FIELD_HINTS[fieldKey];
                    return (
                      <div key={fieldKey}>
                        <label className={labelCls}>
                          {hint ? (
                            <>
                              <span>{hint.label}</span>
                              <span className="ml-1.5 font-mono text-slate-400">{`{{${fieldKey}}}`}</span>
                            </>
                          ) : (
                            <span className="font-mono">{`{{${fieldKey}}}`}</span>
                          )}
                        </label>
                        <input
                          type="text"
                          className={inputCls}
                          placeholder={hint ? hint.placeholder : `Nhập giá trị cho {{${fieldKey}}}`}
                          value={dossier.truong_bo_sung[fieldKey] || ''}
                          onChange={(e) =>
                            onChange({
                              ...dossier,
                              truong_bo_sung: {
                                ...dossier.truong_bo_sung,
                                [fieldKey]: e.target.value,
                              },
                            })
                          }
                        />
                      </div>
                    );
                  })}
                </div>
              </div>
            )}
          </div>
        )}

        {/* TAB I: BỘ HỒ SƠ NỘI BỘ SAU KHI THÀNH LẬP */}
        {activeTab === 'sau_thanh_lap' && (
          <PostIncFormSection dossier={dossier} onChange={onChange} />
        )}

        {/* Thanh điều hướng bước Trước / Tiếp theo */}
        <div className="mt-8 flex items-center justify-between border-t border-slate-200 pt-4">
          <button
            type="button"
            disabled={currentTabIndex <= 0}
            onClick={() => onTabChange(TABS[currentTabIndex - 1].key)}
            className="rounded-md border border-slate-300 bg-white px-4 py-2 text-sm font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-40 whitespace-nowrap cursor-pointer"
          >
            Bước trước
          </button>
          <div className="flex items-center gap-3">
            {currentTabIndex < TABS.length - 1 ? (
              <button
                type="button"
                onClick={() => onTabChange(TABS[currentTabIndex + 1].key)}
                className="rounded-md bg-[#1E3A5F] px-4 py-2 text-sm font-medium text-white hover:bg-[#162C49] whitespace-nowrap cursor-pointer"
              >
                Tiếp theo: {TABS[currentTabIndex + 1].label}
              </button>
            ) : (
              <button
                type="button"
                onClick={onGoToExport}
                className="rounded-md bg-[#1E3A5F] px-4 py-2 text-sm font-medium text-white hover:bg-[#162C49] whitespace-nowrap cursor-pointer"
              >
                Xem trước & Xuất bộ hồ sơ
              </button>
            )}
          </div>
        </div>
      </div>
    </div>
  );
};

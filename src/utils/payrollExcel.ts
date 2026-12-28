import * as XLSX from 'xlsx';
import type { HoSoKhachHang } from '../types/dossier';
import type {
  CheDoThueTNCN,
  KetQuaTinhBangLuongNam,
  NhanSuBangLuong,
  ThongTinBangLuongNam,
  TongHopBangLuongThang,
} from '../types/payroll';
import {
  displayChamCongCode,
  getDayOfWeek,
  getDaysInMonth,
  getWeekdayShortLabel,
  suggestRoleCoefficient,
} from './payrollEngine';

export interface PayrollEmployeeImportResult {
  items: NhanSuBangLuong[];
  skippedCount: number;
  warnings: string[];
  sourceName: string;
  sheetName: string;
}

function normalizeHeader(value: unknown): string {
  return String(value ?? '')
    .trim()
    .toLowerCase()
    .replace(/đ/g, 'd')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/[^a-z0-9]+/g, ' ')
    .trim();
}

function cleanText(rawVal: unknown, formattedVal: unknown): string {
  const fmt = String(formattedVal ?? '').trim();
  const raw = rawVal === null || rawVal === undefined ? '' : String(rawVal).trim();
  return (fmt || raw).replace(/^'+/, '').replace(/\s+/g, ' ').trim();
}

function extractPrecisionString(rawVal: unknown, formattedVal: unknown): string {
  const fmt = String(formattedVal ?? '').trim();
  if (fmt && !/[eE][+-]?\d+/.test(fmt)) {
    return fmt.replace(/^'+/, '').trim();
  }
  if (typeof rawVal === 'number' && Number.isFinite(rawVal)) {
    return Math.round(rawVal).toString();
  }
  return String(rawVal ?? '').replace(/^'+/, '').trim();
}

function cleanNumericId(
  rawVal: unknown,
  formattedVal: unknown,
  expectedLength: 10 | 12
): { value: string; padded: boolean } {
  const base = extractPrecisionString(rawVal, formattedVal);
  if (!base) return { value: '', padded: false };
  const compact = base.replace(/[\s.-]+/g, '');
  if (/^\d+$/.test(compact) && compact.length === expectedLength - 1) {
    return { value: `0${compact}`, padded: true };
  }
  return { value: compact, padded: false };
}

function parseNumber(rawVal: unknown, formattedVal: unknown): number | null {
  if (typeof rawVal === 'number' && Number.isFinite(rawVal)) return rawVal;
  const text = cleanText(rawVal, formattedVal);
  if (!text) return null;
  let cleaned = text.replace(/đồng|dong|vnd|vnđ|đ|%/gi, '').replace(/\s+/g, '').trim();
  if (!cleaned) return null;

  const hasDot = cleaned.includes('.');
  const hasComma = cleaned.includes(',');
  if (hasDot && hasComma) {
    if (cleaned.lastIndexOf(',') > cleaned.lastIndexOf('.')) {
      cleaned = cleaned.replace(/\./g, '').replace(',', '.');
    } else {
      cleaned = cleaned.replace(/,/g, '');
    }
  } else if (hasDot) {
    const parts = cleaned.split('.');
    if (parts.length > 2 || (parts.length === 2 && parts[1].length === 3 && /^\d+$/.test(parts[0]))) {
      cleaned = cleaned.replace(/\./g, '');
    }
  } else if (hasComma) {
    const parts = cleaned.split(',');
    if (parts.length > 2 || (parts.length === 2 && parts[1].length === 3 && /^\d+$/.test(parts[0]))) {
      cleaned = cleaned.replace(/,/g, '');
    } else {
      cleaned = cleaned.replace(',', '.');
    }
  }
  const n = Number(cleaned);
  return Number.isFinite(n) ? n : null;
}

function parseBoolYes(rawVal: unknown, formattedVal: unknown, fallback: boolean): boolean {
  const norm = normalizeHeader(cleanText(rawVal, formattedVal));
  if (!norm) return fallback;
  if (norm === 'khong' || norm === 'no' || norm === 'false' || norm === '0' || norm === 'k' || norm === 'tat') {
    return false;
  }
  if (norm === 'co' || norm === 'yes' || norm === 'true' || norm === '1' || norm === 'x' || norm === 'bat') {
    return true;
  }
  return fallback;
}

function parseTaxMode(rawVal: unknown, formattedVal: unknown): CheDoThueTNCN {
  const norm = normalizeHeader(cleanText(rawVal, formattedVal));
  if (!norm) return 'LUY_TIEN';
  if (norm.includes('10') || norm.includes('vang lai') || norm.includes('thu viec')) {
    return 'KHAU_TRU_10';
  }
  if (norm.includes('khong') || norm.includes('mien') || norm === '0' || norm === 'no') {
    return 'KHONG_KHAU_TRU';
  }
  return 'LUY_TIEN';
}

function forceTextColumns(sheet: XLSX.WorkSheet, colIndices: number[], totalRows: number): void {
  for (let r = 1; r < totalRows; r++) {
    for (const c of colIndices) {
      const addr = XLSX.utils.encode_cell({ r, c });
      const cell = sheet[addr];
      if (cell) {
        cell.t = 's';
        cell.z = '@';
        cell.v = String(cell.v ?? '');
      }
    }
  }
}

// ============================================================
// 1. NHÂN SỰ BẢNG LƯƠNG — TẢI MẪU & IMPORT EXCEL
// ============================================================

type EmpColKey =
  | 'ma_nv'
  | 'ho_ten'
  | 'so_cccd'
  | 'ma_so_thue'
  | 'chuc_danh'
  | 'phong_ban'
  | 'he_so_chuc_danh'
  | 'tu_thang'
  | 'den_thang'
  | 'dong_bhxh'
  | 'che_do_thue'
  | 'so_nguoi_phu_thuoc'
  | 'luong_co_ban'
  | 'pc_an_trua'
  | 'pc_dien_thoai'
  | 'pc_trang_phuc'
  | 'pc_xang_xe'
  | 'pc_khac_chiu_thue';

const EMP_COL_MATCHERS: Record<EmpColKey, string[]> = {
  ma_nv: ['ma nv', 'ma nhan vien', 'manv', 'code'],
  ho_ten: ['ho va ten', 'ho ten', 'ten nhan vien', 'nhan su', 'full name', 'name'],
  so_cccd: ['so cccd', 'cccd', 'cmnd', 'so dinh danh', 'can cuoc'],
  ma_so_thue: ['ma so thue', 'mst', 'mst ca nhan', 'tax id'],
  chuc_danh: ['chuc danh', 'chuc vu', 'vi tri', 'position', 'title'],
  phong_ban: ['phong ban', 'bo phan', 'department'],
  he_so_chuc_danh: ['he so chuc danh', 'he so luong', 'he so', 'weight'],
  tu_thang: ['tu thang', 'thang bat dau', 'bat dau'],
  den_thang: ['den thang', 'thang ket thuc', 'ket thuc'],
  dong_bhxh: ['dong bhxh', 'bhxh', 'bao hiem', 'tham gia bhxh'],
  che_do_thue: ['che do thue', 'thue tncn', 'loai thue', 'tinh thue'],
  so_nguoi_phu_thuoc: ['so nguoi phu thuoc', 'nguoi phu thuoc', 'so npt', 'npt'],
  luong_co_ban: ['luong co ban', 'luong hop dong', 'luong dong bh', 'luong cb', 'base salary'],
  pc_an_trua: ['pc an trua', 'phu cap an trua', 'an trua', 'tien an'],
  pc_dien_thoai: ['pc dien thoai', 'phu cap dien thoai', 'dien thoai'],
  pc_trang_phuc: ['pc trang phuc', 'phu cap trang phuc', 'trang phuc'],
  pc_xang_xe: ['pc xang xe', 'phu cap xang xe', 'xang xe', 'di lai'],
  pc_khac_chiu_thue: ['pc khac', 'phu cap khac', 'phu cap chiu thue', 'trach nhiem'],
};

export function downloadPayrollEmployeeTemplate(): void {
  const headers = [
    'Mã NV',
    'Họ và tên (*)',
    'Số CCCD (12 số)',
    'MST cá nhân',
    'Chức danh',
    'Phòng ban',
    'Hệ số chức danh',
    'Từ tháng',
    'Đến tháng',
    'Đóng BHXH (Có/Không)',
    'Chế độ thuế TNCN (Lũy tiến / 10% / Không)',
    'Số người phụ thuộc',
    'Lương cơ bản (VNĐ)',
    'PC Ăn trưa',
    'PC Điện thoại',
    'PC Trang phục',
    'PC Xăng xe',
    'PC Khác chịu thuế',
  ];

  const rows: (string | number)[][] = [
    headers,
    [
      'NV01',
      'NGUYỄN VĂN AN',
      '079088012345',
      '8012345678',
      'Giám đốc',
      'Ban Giám đốc',
      2.0,
      1,
      12,
      'Có',
      'Lũy tiến',
      1,
      18000000,
      730000,
      500000,
      400000,
      500000,
      0,
    ],
    [
      'NV02',
      'TRẦN THỊ BÌNH',
      '001192056789',
      '8098765432',
      'Kế toán trưởng',
      'Phòng Kế toán',
      1.5,
      1,
      12,
      'Có',
      'Lũy tiến',
      0,
      13000000,
      730000,
      400000,
      400000,
      300000,
      0,
    ],
    [
      'NV03',
      'LÊ MINH CƯỜNG',
      '048095001122',
      '8122334455',
      'Nhân viên kinh doanh',
      'Phòng Kinh doanh',
      1.0,
      3,
      12,
      'Có',
      'Lũy tiến',
      0,
      9000000,
      730000,
      300000,
      400000,
      300000,
      0,
    ],
    [
      'NV04',
      'PHẠM THU HÀ',
      '036198004455',
      '',
      'Cộng tác viên nội dung',
      'Phòng Marketing',
      0.7,
      1,
      12,
      'Không',
      '10%',
      0,
      6000000,
      0,
      0,
      0,
      0,
      0,
    ],
  ];

  const ws = XLSX.utils.aoa_to_sheet(rows);
  forceTextColumns(ws, [0, 2, 3], rows.length);
  ws['!cols'] = [
    { wch: 10 },
    { wch: 26 },
    { wch: 18 },
    { wch: 16 },
    { wch: 22 },
    { wch: 18 },
    { wch: 16 },
    { wch: 10 },
    { wch: 10 },
    { wch: 20 },
    { wch: 34 },
    { wch: 18 },
    { wch: 18 },
    { wch: 14 },
    { wch: 14 },
    { wch: 14 },
    { wch: 14 },
    { wch: 18 },
  ];

  const guideRows = [
    ['HƯỚNG DẪN NHẬP FILE EXCEL — DANH SÁCH NHÂN SỰ BẢNG LƯƠNG'],
    ['1. Cột bắt buộc: "Họ và tên (*)". Các dòng trống hoặc dòng Tổng cộng sẽ tự động bỏ qua.'],
    ['2. Số CCCD (12 số) & MST cá nhân (10 số): giữ dạng Text; nếu Excel mất số 0 ở đầu, hệ thống tự động khôi phục.'],
    ['3. Hệ số chức danh: dùng để tự phân bổ quỹ lương năm (VD: Giám đốc 2.0, Kế toán trưởng 1.5, Nhân viên 1.0). Nếu bỏ trống, hệ thống tự gợi ý theo chức danh.'],
    ['4. Từ tháng / Đến tháng: nhập số từ 1 đến 12 (mặc định 1 đến 12).'],
    ['5. Đóng BHXH: nhập "Có" hoặc "Không".'],
    ['6. Chế độ thuế TNCN: nhập "Lũy tiến", "10%" hoặc "Không".'],
    ['7. Trước khi nhập hồ sơ thật, hãy xóa các dòng ví dụ mẫu ở sheet "DanhSachNhanSu".'],
  ];
  const wsGuide = XLSX.utils.aoa_to_sheet(guideRows);
  wsGuide['!cols'] = [{ wch: 105 }];

  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'DanhSachNhanSu');
  XLSX.utils.book_append_sheet(wb, wsGuide, 'HuongDan');
  XLSX.writeFile(wb, 'Mau_Import_NhanSu_BangLuong.xlsx');
}

export async function parsePayrollEmployeesFromExcel(
  file: File,
  existingCount = 0
): Promise<PayrollEmployeeImportResult> {
  const buffer = await file.arrayBuffer();
  const workbook = XLSX.read(buffer, { type: 'array', cellDates: false });
  if (!workbook.SheetNames.length) {
    throw new Error('File Excel không có trang tính nào.');
  }

  const sheetName =
    workbook.SheetNames.find((n) => {
      const norm = normalizeHeader(n);
      return !norm.includes('huong dan') && !norm.includes('guide');
    }) || workbook.SheetNames[0];

  const sheet = workbook.Sheets[sheetName];
  const rawRows = XLSX.utils.sheet_to_json<unknown[]>(sheet, { header: 1, raw: true, defval: '' });
  const fmtRows = XLSX.utils.sheet_to_json<unknown[]>(sheet, { header: 1, raw: false, defval: '' });

  // Tìm dòng tiêu đề tốt nhất trong 15 dòng đầu
  let headerRowIndex = -1;
  let bestScore = -1;
  let bestMap: Partial<Record<EmpColKey, number>> = {};

  const maxScan = Math.min(fmtRows.length, 15);
  for (let r = 0; r < maxScan; r++) {
    const row = fmtRows[r] || [];
    const normCells = row.map((c) => normalizeHeader(c));
    const colMap: Partial<Record<EmpColKey, number>> = {};
    const usedCols = new Set<number>();

    (Object.keys(EMP_COL_MATCHERS) as EmpColKey[]).forEach((key) => {
      for (let c = 0; c < normCells.length; c++) {
        if (usedCols.has(c) || !normCells[c]) continue;
        if (EMP_COL_MATCHERS[key].some((alias) => normCells[c] === alias)) {
          colMap[key] = c;
          usedCols.add(c);
          break;
        }
      }
    });
    (Object.keys(EMP_COL_MATCHERS) as EmpColKey[]).forEach((key) => {
      if (colMap[key] !== undefined) return;
      const sortedAliases = [...EMP_COL_MATCHERS[key]].sort((a, b) => b.length - a.length);
      for (let c = 0; c < normCells.length; c++) {
        if (usedCols.has(c) || !normCells[c]) continue;
        if (sortedAliases.some((alias) => normCells[c].includes(alias))) {
          colMap[key] = c;
          usedCols.add(c);
          break;
        }
      }
    });

    const matched = Object.keys(colMap).length;
    const score = matched + (colMap.ho_ten !== undefined ? 10 : 0);
    if (matched >= 1 && score > bestScore) {
      bestScore = score;
      headerRowIndex = r;
      bestMap = colMap;
    }
  }

  if (headerRowIndex === -1 || bestMap.ho_ten === undefined) {
    throw new Error(
      'Không nhận diện được cột "Họ và tên". Vui lòng tải file Excel mẫu và nhập đúng dòng tiêu đề.'
    );
  }

  const getCell = (rowIndex: number, key: EmpColKey) => {
    const col = bestMap[key];
    if (col === undefined) return { raw: '', fmt: '' };
    return {
      raw: rawRows[rowIndex]?.[col] ?? '',
      fmt: fmtRows[rowIndex]?.[col] ?? '',
    };
  };

  const items: NhanSuBangLuong[] = [];
  const warnings: string[] = [];
  let skippedCount = 0;
  let paddedZeroCount = 0;
  let seq = existingCount + 1;

  for (let r = headerRowIndex + 1; r < Math.max(rawRows.length, fmtRows.length); r++) {
    const nameCell = getCell(r, 'ho_ten');
    const hoTen = cleanText(nameCell.raw, nameCell.fmt);
    const cccdCell = getCell(r, 'so_cccd');
    const cccdRawText = cleanText(cccdCell.raw, cccdCell.fmt);

    if (!hoTen && !cccdRawText) continue;
    const normName = normalizeHeader(hoTen);
    if (normName === 'tong cong' || normName === 'tong' || normName === 'total') continue;
    if (!hoTen) {
      skippedCount++;
      warnings.push(`Dòng ${r + 1}: thiếu Họ và tên nên đã bỏ qua.`);
      continue;
    }

    const maNvCell = getCell(r, 'ma_nv');
    const maNv = cleanText(maNvCell.raw, maNvCell.fmt) || `NV${String(seq).padStart(2, '0')}`;

    const cccd = cleanNumericId(cccdCell.raw, cccdCell.fmt, 12);
    if (cccd.padded) paddedZeroCount++;

    const mstCell = getCell(r, 'ma_so_thue');
    const mst = cleanNumericId(mstCell.raw, mstCell.fmt, 10);
    if (mst.padded) paddedZeroCount++;

    const chucDanhCell = getCell(r, 'chuc_danh');
    const chucDanh = cleanText(chucDanhCell.raw, chucDanhCell.fmt) || 'Nhân viên';

    const phongBanCell = getCell(r, 'phong_ban');
    const phongBan = cleanText(phongBanCell.raw, phongBanCell.fmt) || 'Văn phòng';

    const heSoParsed = parseNumber(getCell(r, 'he_so_chuc_danh').raw, getCell(r, 'he_so_chuc_danh').fmt);
    const heSo = heSoParsed && heSoParsed > 0 ? Number(heSoParsed.toFixed(2)) : suggestRoleCoefficient(chucDanh);

    const tuThangParsed = parseNumber(getCell(r, 'tu_thang').raw, getCell(r, 'tu_thang').fmt);
    const denThangParsed = parseNumber(getCell(r, 'den_thang').raw, getCell(r, 'den_thang').fmt);
    const tuThang = Math.max(1, Math.min(12, Math.round(tuThangParsed ?? 1)));
    const denThang = Math.max(tuThang, Math.min(12, Math.round(denThangParsed ?? 12)));

    const bhCell = getCell(r, 'dong_bhxh');
    const dongBhxh = parseBoolYes(bhCell.raw, bhCell.fmt, true);

    const taxCell = getCell(r, 'che_do_thue');
    const cheDoThue = parseTaxMode(taxCell.raw, taxCell.fmt);

    const nptParsed = parseNumber(getCell(r, 'so_nguoi_phu_thuoc').raw, getCell(r, 'so_nguoi_phu_thuoc').fmt);
    const soNpt = Math.max(0, Math.round(nptParsed ?? 0));

    const lcbParsed = parseNumber(getCell(r, 'luong_co_ban').raw, getCell(r, 'luong_co_ban').fmt);
    const luongCoBan = Math.max(0, Math.round(lcbParsed ?? Math.round((8_000_000 * heSo) / 500_000) * 500_000));

    const pcAnTrua = Math.max(0, Math.round(parseNumber(getCell(r, 'pc_an_trua').raw, getCell(r, 'pc_an_trua').fmt) ?? 730_000));
    const pcDienThoai = Math.max(0, Math.round(parseNumber(getCell(r, 'pc_dien_thoai').raw, getCell(r, 'pc_dien_thoai').fmt) ?? 300_000));
    const pcTrangPhuc = Math.max(0, Math.round(parseNumber(getCell(r, 'pc_trang_phuc').raw, getCell(r, 'pc_trang_phuc').fmt) ?? 400_000));
    const pcXangXe = Math.max(0, Math.round(parseNumber(getCell(r, 'pc_xang_xe').raw, getCell(r, 'pc_xang_xe').fmt) ?? 300_000));
    const pcKhac = Math.max(0, Math.round(parseNumber(getCell(r, 'pc_khac_chiu_thue').raw, getCell(r, 'pc_khac_chiu_thue').fmt) ?? 0));

    items.push({
      id: `nv_${Date.now()}_${seq}_${Math.random().toString(36).slice(2, 5)}`,
      ma_nv: maNv,
      ho_ten: hoTen,
      so_cccd: cccd.value,
      ma_so_thue: mst.value,
      chuc_danh: chucDanh,
      phong_ban: phongBan,
      he_so_chuc_danh: heSo,
      tu_thang: tuThang,
      den_thang: denThang,
      dong_bhxh: dongBhxh,
      che_do_thue: cheDoThue,
      so_nguoi_phu_thuoc: soNpt,
      luong_co_ban: luongCoBan,
      pc_an_trua: pcAnTrua,
      pc_dien_thoai: pcDienThoai,
      pc_trang_phuc: pcTrangPhuc,
      pc_xang_xe: pcXangXe,
      pc_khac_chiu_thue: pcKhac,
    });
    seq++;
  }

  if (items.length === 0) {
    throw new Error('Không tìm thấy nhân sự hợp lệ nào trong file Excel.');
  }

  if (paddedZeroCount > 0) {
    warnings.unshift(
      `Đã tự động khôi phục số 0 ở đầu cho ${paddedZeroCount} mã CCCD / MST bị Excel chuyển sang dạng số.`
    );
  }

  return {
    items,
    skippedCount,
    warnings,
    sourceName: file.name,
    sheetName,
  };
}

// ============================================================
// 2. XUẤT EXCEL (.XLSX) ĐA TRANG CÓ CÔNG THỨC SỐNG
// ============================================================

function setCell(ws: XLSX.WorkSheet, r: number, c: number, cell: XLSX.CellObject): void {
  const addr = XLSX.utils.encode_cell({ r, c });
  ws[addr] = cell;
}

function setText(ws: XLSX.WorkSheet, r: number, c: number, value: string): void {
  setCell(ws, r, c, { t: 's', v: value, z: '@' });
}

function setNum(ws: XLSX.WorkSheet, r: number, c: number, value: number, fmt = '#,##0'): void {
  setCell(ws, r, c, { t: 'n', v: value, z: fmt });
}

function setFormula(
  ws: XLSX.WorkSheet,
  r: number,
  c: number,
  formula: string,
  value: number,
  fmt = '#,##0'
): void {
  setCell(ws, r, c, { t: 'n', f: formula, v: value, z: fmt });
}

function finalizeSheetRange(ws: XLSX.WorkSheet, maxRow: number, maxCol: number): void {
  ws['!ref'] = XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: maxRow, c: maxCol } });
}

function taxModeExcelLabel(mode: CheDoThueTNCN): string {
  if (mode === 'KHAU_TRU_10') return '10%';
  if (mode === 'KHONG_KHAU_TRU') return 'Không';
  return 'Lũy tiến';
}

function buildPitFormula(taxModeRef: string, taxableIncomeRef: string): string {
  return (
    `IF(${taxModeRef}="Không",0,` +
    `IF(${taxModeRef}="10%",IF(${taxableIncomeRef}>=2000000,ROUND(${taxableIncomeRef}*0.1,0),0),` +
    `IF(${taxableIncomeRef}<=0,0,` +
    `IF(${taxableIncomeRef}<=5000000,ROUND(${taxableIncomeRef}*0.05,0),` +
    `IF(${taxableIncomeRef}<=10000000,ROUND(${taxableIncomeRef}*0.1-250000,0),` +
    `IF(${taxableIncomeRef}<=18000000,ROUND(${taxableIncomeRef}*0.15-750000,0),` +
    `IF(${taxableIncomeRef}<=32000000,ROUND(${taxableIncomeRef}*0.2-1650000,0),` +
    `IF(${taxableIncomeRef}<=52000000,ROUND(${taxableIncomeRef}*0.25-3250000,0),` +
    `IF(${taxableIncomeRef}<=80000000,ROUND(${taxableIncomeRef}*0.3-5850000,0),` +
    `ROUND(${taxableIncomeRef}*0.35-9850000,0))))))))))`
  );
}

function buildCompanyAddress(dossier: HoSoKhachHang): string {
  return [
    dossier.doanh_nghiep.so_nha_duong,
    dossier.doanh_nghiep.xa_phuong,
    dossier.doanh_nghiep.tinh_thanh_pho,
  ]
    .filter(Boolean)
    .join(', ');
}

function buildTimesheetSheet(
  dossier: HoSoKhachHang,
  config: ThongTinBangLuongNam,
  result: KetQuaTinhBangLuongNam,
  month: number
): XLSX.WorkSheet {
  const ws: XLSX.WorkSheet = {};
  const days = getDaysInMonth(config.nam, month);
  const mObj = result.months[month - 1];
  const tsMap = result.timesheetsByMonth[month] || {};
  const companyName = dossier.doanh_nghiep.ten_cong_ty || dossier.ten_hien_thi || 'DOANH NGHIỆP';
  const mst = dossier.doanh_nghiep.ma_so_doanh_nghiep || '';
  const addr = buildCompanyAddress(dossier);

  setText(ws, 0, 0, companyName.toUpperCase());
  setText(ws, 0, 34, 'Mẫu số: 01a - LĐTL');
  setText(ws, 1, 0, `MST: ${mst || '...'} · Địa chỉ: ${addr || '...'}`);
  setText(
    ws,
    3,
    0,
    `BẢNG CHẤM CÔNG THÁNG ${String(month).padStart(2, '0')} NĂM ${config.nam}`
  );
  setText(
    ws,
    4,
    0,
    `Công chuẩn tháng: ${mObj.cong_chuan} ngày · Ký hiệu: X = 1 công, X/2 = 0.5 công, L = Nghỉ lễ (1 công), P = Nghỉ phép (1 công), KL = Nghỉ không lương`
  );

  // Header rows (r=6 -> Excel Row 7, r=7 -> Excel Row 8)
  setText(ws, 6, 0, 'STT');
  setText(ws, 6, 1, 'Mã NV');
  setText(ws, 6, 2, 'Họ và tên');
  setText(ws, 6, 3, 'Chức danh');
  for (let d = 1; d <= 31; d++) {
    if (d <= days) {
      setNum(ws, 6, 3 + d, d, '0');
      setText(ws, 7, 3 + d, getWeekdayShortLabel(getDayOfWeek(config.nam, month, d)));
    } else {
      setText(ws, 6, 3 + d, '');
      setText(ws, 7, 3 + d, '');
    }
  }
  setText(ws, 6, 35, 'Công làm');
  setText(ws, 6, 36, 'Nghỉ lễ (L)');
  setText(ws, 6, 37, 'Nghỉ phép (P)');
  setText(ws, 6, 38, 'Không lương');
  setText(ws, 6, 39, 'Tổng công hưởng lương');

  const startDataRow = 8; // Excel Row 9
  const empCount = config.nhan_su.length;

  config.nhan_su.forEach((emp, idx) => {
    const r = startDataRow + idx;
    const er = r + 1;
    const summary = tsMap[emp.id];

    setNum(ws, r, 0, idx + 1, '0');
    setText(ws, r, 1, emp.ma_nv);
    setText(ws, r, 2, emp.ho_ten);
    setText(ws, r, 3, emp.chuc_danh);

    for (let d = 1; d <= 31; d++) {
      if (d <= days && summary) {
        setText(ws, r, 3 + d, displayChamCongCode(summary.codes[d - 1] || ''));
      } else {
        setText(ws, r, 3 + d, '');
      }
    }

    const dayRange = `E${er}:AI${er}`;
    setFormula(
      ws,
      r,
      35,
      `COUNTIF(${dayRange},"X")+COUNTIF(${dayRange},"X/2")*0.5`,
      summary?.cong_di_lam ?? 0,
      '0.##'
    );
    setFormula(ws, r, 36, `COUNTIF(${dayRange},"L")`, summary?.cong_le ?? 0, '0.##');
    setFormula(ws, r, 37, `COUNTIF(${dayRange},"P")`, summary?.cong_phep ?? 0, '0.##');
    setFormula(ws, r, 38, `COUNTIF(${dayRange},"KL")`, summary?.nghi_khong_luong ?? 0, '0.##');
    setFormula(
      ws,
      r,
      39,
      `AJ${er}+AK${er}+AL${er}`,
      summary?.tong_cong_huong_luong ?? 0,
      '0.##'
    );
  });

  const totalRow = startDataRow + empCount;
  setText(ws, totalRow, 2, 'TỔNG CỘNG');
  if (empCount > 0) {
    const firstEr = startDataRow + 1;
    const lastEr = startDataRow + empCount;
    const sumCols = [
      { col: 35, letter: 'AJ', val: config.nhan_su.reduce((s, e) => s + (tsMap[e.id]?.cong_di_lam ?? 0), 0) },
      { col: 36, letter: 'AK', val: config.nhan_su.reduce((s, e) => s + (tsMap[e.id]?.cong_le ?? 0), 0) },
      { col: 37, letter: 'AL', val: config.nhan_su.reduce((s, e) => s + (tsMap[e.id]?.cong_phep ?? 0), 0) },
      { col: 38, letter: 'AM', val: config.nhan_su.reduce((s, e) => s + (tsMap[e.id]?.nghi_khong_luong ?? 0), 0) },
      { col: 39, letter: 'AN', val: config.nhan_su.reduce((s, e) => s + (tsMap[e.id]?.tong_cong_huong_luong ?? 0), 0) },
    ];
    for (const sc of sumCols) {
      setFormula(ws, totalRow, sc.col, `SUM(${sc.letter}${firstEr}:${sc.letter}${lastEr})`, sc.val, '0.##');
    }
  }

  const sigRow = totalRow + 2;
  setText(ws, sigRow, 2, 'NGƯỜI CHẤM CÔNG');
  setText(ws, sigRow, 16, 'PHỤ TRÁCH BỘ PHẬN');
  setText(ws, sigRow, 32, 'GIÁM ĐỐC');
  setText(ws, sigRow + 1, 2, '(Ký, họ tên)');
  setText(ws, sigRow + 1, 16, '(Ký, họ tên)');
  setText(ws, sigRow + 1, 32, '(Ký, họ tên, đóng dấu)');

  const gdName = dossier.nguoi_dai_dien?.[0]?.ho_ten || '';
  if (config.nguoi_lap_bieu) setText(ws, sigRow + 5, 2, config.nguoi_lap_bieu);
  if (gdName) setText(ws, sigRow + 5, 32, gdName);

  ws['!merges'] = [
    { s: { r: 3, c: 0 }, e: { r: 3, c: 39 } },
    { s: { r: 4, c: 0 }, e: { r: 4, c: 39 } },
    { s: { r: 6, c: 0 }, e: { r: 7, c: 0 } },
    { s: { r: 6, c: 1 }, e: { r: 7, c: 1 } },
    { s: { r: 6, c: 2 }, e: { r: 7, c: 2 } },
    { s: { r: 6, c: 3 }, e: { r: 7, c: 3 } },
    { s: { r: 6, c: 35 }, e: { r: 7, c: 35 } },
    { s: { r: 6, c: 36 }, e: { r: 7, c: 36 } },
    { s: { r: 6, c: 37 }, e: { r: 7, c: 37 } },
    { s: { r: 6, c: 38 }, e: { r: 7, c: 38 } },
    { s: { r: 6, c: 39 }, e: { r: 7, c: 39 } },
  ];

  ws['!cols'] = [
    { wch: 5 },
    { wch: 9 },
    { wch: 24 },
    { wch: 18 },
    ...Array.from({ length: 31 }, () => ({ wch: 4.5 })),
    { wch: 10 },
    { wch: 10 },
    { wch: 11 },
    { wch: 11 },
    { wch: 14 },
  ];

  finalizeSheetRange(ws, sigRow + 6, 39);
  return ws;
}

function buildMonthlyPayrollSheet(
  dossier: HoSoKhachHang,
  config: ThongTinBangLuongNam,
  monthData: TongHopBangLuongThang,
  timesheetSheetName: string
): XLSX.WorkSheet {
  const ws: XLSX.WorkSheet = {};
  const p = config.tham_so;
  const companyName = dossier.doanh_nghiep.ten_cong_ty || dossier.ten_hien_thi || 'DOANH NGHIỆP';
  const mst = dossier.doanh_nghiep.ma_so_doanh_nghiep || '';
  const addr = buildCompanyAddress(dossier);

  setText(ws, 0, 0, companyName.toUpperCase());
  setText(ws, 0, 23, 'Mẫu số: 02 - LĐTL');
  setText(ws, 1, 0, `MST: ${mst || '...'} · Địa chỉ: ${addr || '...'}`);
  setText(
    ws,
    3,
    0,
    `BẢNG THANH TOÁN TIỀN LƯƠNG THÁNG ${String(monthData.month).padStart(2, '0')} NĂM ${config.nam}`
  );
  setText(ws, 4, 0, 'Đơn vị tính: Đồng Việt Nam (VNĐ)');

  const headers = [
    'STT',
    'Mã NV',
    'Họ và tên',
    'Chức danh',
    'Số CCCD',
    'MST cá nhân',
    'Đóng BHXH',
    'Chế độ thuế',
    'Số NPT',
    'Lương cơ bản',
    'Công chuẩn',
    'Công thực tế',
    'Lương theo công',
    'PC Ăn trưa',
    'PC Điện thoại',
    'PC Trang phục',
    'PC Xăng xe',
    'PC Khác & Thưởng',
    'PC Miễn thuế',
    'Tổng thu nhập (Gross)',
    'BHXH/BHYT/BHTN NLĐ',
    'Giảm trừ gia cảnh',
    'Thu nhập tính thuế',
    'Thuế TNCN',
    'Thực lĩnh (Net)',
    'BHXH/BHYT/BHTN DN',
    'Tổng chi phí DN',
    'Ghi chú',
  ];
  headers.forEach((h, idx) => setText(ws, 6, idx, h));

  const startDataRow = 7; // Excel Row 8
  const empCount = monthData.rows.length;

  monthData.rows.forEach((row, idx) => {
    const r = startDataRow + idx;
    const er = r + 1; // Excel row number (8, 9, ...)
    const tsEr = 9 + idx; // Corresponding row on ChamCong_Txx (starts at Excel Row 9)

    setNum(ws, r, 0, idx + 1, '0');
    setText(ws, r, 1, row.emp.ma_nv);
    setText(ws, r, 2, row.emp.ho_ten);
    setText(ws, r, 3, row.emp.chuc_danh);
    setText(ws, r, 4, row.emp.so_cccd);
    setText(ws, r, 5, row.emp.ma_so_thue);
    setText(ws, r, 6, row.emp.dong_bhxh ? 'Có' : 'Không');
    setText(ws, r, 7, taxModeExcelLabel(row.emp.che_do_thue));
    setNum(ws, r, 8, row.emp.so_nguoi_phu_thuoc, '0');

    setNum(ws, r, 9, row.luong_co_ban);
    setNum(ws, r, 10, row.cong_chuan, '0.##');
    setFormula(ws, r, 11, `'${timesheetSheetName}'!AN${tsEr}`, row.tong_cong_huong_luong, '0.##');
    setFormula(ws, r, 12, `IF(K${er}>0,ROUND(J${er}*L${er}/K${er},0),0)`, row.luong_theo_cong);

    setNum(ws, r, 13, row.pc_an_trua);
    setNum(ws, r, 14, row.pc_dien_thoai);
    setNum(ws, r, 15, row.pc_trang_phuc);
    setNum(ws, r, 16, row.pc_xang_xe);
    setNum(ws, r, 17, row.pc_khac_chiu_thue + row.thuong_them);

    setFormula(
      ws,
      r,
      18,
      `MIN(N${er},${p.tran_an_trua_mien_thue})+O${er}+MIN(P${er},${p.tran_trang_phuc_mien_thue_thang})`,
      row.phu_cap_mien_thue
    );
    setFormula(ws, r, 19, `MAX(0,M${er}+SUM(N${er}:R${er}))`, row.tong_thu_nhap);

    setFormula(
      ws,
      r,
      20,
      `IF(AND(G${er}="Có",L${er}>0,J${er}>0),ROUND(MIN(J${er},${p.tran_dong_bhxh_bhyt})*${p.bhxh_nld / 100},0)+ROUND(MIN(J${er},${p.tran_dong_bhxh_bhyt})*${p.bhyt_nld / 100},0)+ROUND(MIN(J${er},${p.tran_dong_bhtn})*${p.bhtn_nld / 100},0),0)`,
      row.tong_bh_nld
    );

    setFormula(
      ws,
      r,
      21,
      `IF(AND(H${er}="Lũy tiến",L${er}>0),${p.giam_tru_ban_than}+I${er}*${p.giam_tru_nguoi_phu_thuoc},0)`,
      row.giam_tru_gia_canh
    );

    setFormula(
      ws,
      r,
      22,
      `IF(H${er}="Lũy tiến",MAX(0,T${er}-S${er}-U${er}-V${er}),IF(H${er}="10%",MAX(0,T${er}-S${er}),0))`,
      row.thu_nhap_tinh_thue
    );

    setFormula(ws, r, 23, buildPitFormula(`H${er}`, `W${er}`), row.thue_tncn);
    setFormula(ws, r, 24, `T${er}-U${er}-X${er}`, row.thuc_linh);

    setFormula(
      ws,
      r,
      25,
      `IF(AND(G${er}="Có",L${er}>0,J${er}>0),ROUND(MIN(J${er},${p.tran_dong_bhxh_bhyt})*${p.bhxh_dn / 100},0)+ROUND(MIN(J${er},${p.tran_dong_bhxh_bhyt})*${p.bhyt_dn / 100},0)+ROUND(MIN(J${er},${p.tran_dong_bhtn})*${p.bhtn_dn / 100},0),0)`,
      row.tong_bh_dn
    );

    setFormula(ws, r, 26, `T${er}+Z${er}`, row.tong_chi_phi_dn);
    setText(ws, r, 27, row.ghi_chu);
  });

  const totalRow = startDataRow + empCount;
  setText(ws, totalRow, 2, 'TỔNG CỘNG');
  if (empCount > 0) {
    const firstEr = startDataRow + 1;
    const lastEr = startDataRow + empCount;
    const sumSpecs: Array<{ col: number; val: number }> = [
      { col: 9, val: monthData.totals.luong_co_ban },
      { col: 12, val: monthData.totals.luong_theo_cong },
      { col: 13, val: monthData.rows.reduce((s, r) => s + r.pc_an_trua, 0) },
      { col: 14, val: monthData.rows.reduce((s, r) => s + r.pc_dien_thoai, 0) },
      { col: 15, val: monthData.rows.reduce((s, r) => s + r.pc_trang_phuc, 0) },
      { col: 16, val: monthData.rows.reduce((s, r) => s + r.pc_xang_xe, 0) },
      { col: 17, val: monthData.rows.reduce((s, r) => s + r.pc_khac_chiu_thue + r.thuong_them, 0) },
      { col: 18, val: monthData.totals.phu_cap_mien_thue },
      { col: 19, val: monthData.totals.tong_thu_nhap },
      { col: 20, val: monthData.totals.tong_bh_nld },
      { col: 21, val: monthData.rows.reduce((s, r) => s + r.giam_tru_gia_canh, 0) },
      { col: 22, val: monthData.totals.thu_nhap_tinh_thue },
      { col: 23, val: monthData.totals.thue_tncn },
      { col: 24, val: monthData.totals.thuc_linh },
      { col: 25, val: monthData.totals.tong_bh_dn },
      { col: 26, val: monthData.totals.tong_chi_phi_dn },
    ];
    for (const sp of sumSpecs) {
      const colLetter = XLSX.utils.encode_col(sp.col);
      setFormula(ws, totalRow, sp.col, `SUM(${colLetter}${firstEr}:${colLetter}${lastEr})`, sp.val);
    }
  }

  const sigRow = totalRow + 2;
  setText(ws, sigRow, 2, 'NGƯỜI LẬP BIỂU');
  setText(ws, sigRow, 12, 'KẾ TOÁN TRƯỞNG');
  setText(ws, sigRow, 22, 'GIÁM ĐỐC');
  setText(ws, sigRow + 1, 2, '(Ký, họ tên)');
  setText(ws, sigRow + 1, 12, '(Ký, họ tên)');
  setText(ws, sigRow + 1, 22, '(Ký, họ tên, đóng dấu)');

  const kttName = dossier.thue_ke_toan?.ho_ten_ke_toan_truong || '';
  const gdName = dossier.nguoi_dai_dien?.[0]?.ho_ten || '';
  if (config.nguoi_lap_bieu) setText(ws, sigRow + 5, 2, config.nguoi_lap_bieu);
  if (kttName) setText(ws, sigRow + 5, 12, kttName);
  if (gdName) setText(ws, sigRow + 5, 22, gdName);

  ws['!merges'] = [
    { s: { r: 3, c: 0 }, e: { r: 3, c: 26 } },
    { s: { r: 4, c: 0 }, e: { r: 4, c: 26 } },
  ];

  ws['!cols'] = [
    { wch: 5 },
    { wch: 9 },
    { wch: 24 },
    { wch: 18 },
    { wch: 16 },
    { wch: 14 },
    { wch: 11 },
    { wch: 11 },
    { wch: 8 },
    { wch: 15 },
    { wch: 11 },
    { wch: 12 },
    { wch: 15 },
    { wch: 13 },
    { wch: 13 },
    { wch: 13 },
    { wch: 13 },
    { wch: 15 },
    { wch: 14 },
    { wch: 17 },
    { wch: 16 },
    { wch: 15 },
    { wch: 15 },
    { wch: 14 },
    { wch: 17 },
    { wch: 16 },
    { wch: 17 },
    { wch: 24 },
  ];

  finalizeSheetRange(ws, sigRow + 6, 27);
  return ws;
}

function buildMonth13Sheet(
  dossier: HoSoKhachHang,
  config: ThongTinBangLuongNam,
  month13: TongHopBangLuongThang
): XLSX.WorkSheet {
  const ws: XLSX.WorkSheet = {};
  const p = config.tham_so;
  const companyName = dossier.doanh_nghiep.ten_cong_ty || dossier.ten_hien_thi || 'DOANH NGHIỆP';
  const mst = dossier.doanh_nghiep.ma_so_doanh_nghiep || '';
  const addr = buildCompanyAddress(dossier);

  setText(ws, 0, 0, companyName.toUpperCase());
  setText(ws, 0, 14, 'Mẫu số: 02 - LĐTL');
  setText(ws, 1, 0, `MST: ${mst || '...'} · Địa chỉ: ${addr || '...'}`);
  setText(ws, 3, 0, `BẢNG THANH TOÁN LƯƠNG THÁNG 13 NĂM ${config.nam}`);
  setText(ws, 4, 0, 'Đơn vị tính: Đồng Việt Nam (VNĐ) · Không trích đóng BHXH/BHYT/BHTN trên khoản thưởng tháng 13');

  const headers = [
    'STT',
    'Mã NV',
    'Họ và tên',
    'Chức danh',
    'Số CCCD',
    'MST cá nhân',
    'Chế độ thuế',
    'Số NPT',
    'Số tháng làm',
    'Lương tháng 13',
    'Thưởng / Điều chỉnh',
    'Tổng thu nhập',
    'Giảm trừ gia cảnh',
    'Thu nhập tính thuế',
    'Thuế TNCN',
    'Thực lĩnh (Net)',
    'Tổng chi phí DN',
    'Ghi chú',
  ];
  headers.forEach((h, idx) => setText(ws, 6, idx, h));

  const startDataRow = 7;
  const empCount = month13.rows.length;

  month13.rows.forEach((row, idx) => {
    const r = startDataRow + idx;
    const er = r + 1;
    setNum(ws, r, 0, idx + 1, '0');
    setText(ws, r, 1, row.emp.ma_nv);
    setText(ws, r, 2, row.emp.ho_ten);
    setText(ws, r, 3, row.emp.chuc_danh);
    setText(ws, r, 4, row.emp.so_cccd);
    setText(ws, r, 5, row.emp.ma_so_thue);
    setText(ws, r, 6, taxModeExcelLabel(row.emp.che_do_thue));
    setNum(ws, r, 7, row.emp.so_nguoi_phu_thuoc, '0');
    setNum(ws, r, 8, row.tong_cong_huong_luong, '0');
    setNum(ws, r, 9, row.luong_co_ban);
    setNum(ws, r, 10, row.thuong_them);
    setFormula(ws, r, 11, `MAX(0,J${er}+K${er})`, row.tong_thu_nhap);
    setFormula(
      ws,
      r,
      12,
      `IF(AND(G${er}="Lũy tiến",L${er}>0),${p.giam_tru_ban_than}+H${er}*${p.giam_tru_nguoi_phu_thuoc},0)`,
      row.giam_tru_gia_canh
    );
    setFormula(
      ws,
      r,
      13,
      `IF(G${er}="Lũy tiến",MAX(0,L${er}-M${er}),IF(G${er}="10%",L${er},0))`,
      row.thu_nhap_tinh_thue
    );
    setFormula(ws, r, 14, buildPitFormula(`G${er}`, `N${er}`), row.thue_tncn);
    setFormula(ws, r, 15, `L${er}-O${er}`, row.thuc_linh);
    setFormula(ws, r, 16, `L${er}`, row.tong_chi_phi_dn);
    setText(ws, r, 17, row.ghi_chu);
  });

  const totalRow = startDataRow + empCount;
  setText(ws, totalRow, 2, 'TỔNG CỘNG');
  if (empCount > 0) {
    const firstEr = startDataRow + 1;
    const lastEr = startDataRow + empCount;
    const sumCols = [
      { col: 9, val: month13.totals.luong_co_ban },
      { col: 10, val: month13.totals.thuong_them },
      { col: 11, val: month13.totals.tong_thu_nhap },
      { col: 12, val: month13.rows.reduce((s, r) => s + r.giam_tru_gia_canh, 0) },
      { col: 13, val: month13.totals.thu_nhap_tinh_thue },
      { col: 14, val: month13.totals.thue_tncn },
      { col: 15, val: month13.totals.thuc_linh },
      { col: 16, val: month13.totals.tong_chi_phi_dn },
    ];
    for (const sc of sumCols) {
      const colLetter = XLSX.utils.encode_col(sc.col);
      setFormula(ws, totalRow, sc.col, `SUM(${colLetter}${firstEr}:${colLetter}${lastEr})`, sc.val);
    }
  }

  const sigRow = totalRow + 2;
  setText(ws, sigRow, 2, 'NGƯỜI LẬP BIỂU');
  setText(ws, sigRow, 8, 'KẾ TOÁN TRƯỞNG');
  setText(ws, sigRow, 14, 'GIÁM ĐỐC');

  ws['!merges'] = [
    { s: { r: 3, c: 0 }, e: { r: 3, c: 17 } },
    { s: { r: 4, c: 0 }, e: { r: 4, c: 17 } },
  ];

  ws['!cols'] = [
    { wch: 5 },
    { wch: 9 },
    { wch: 24 },
    { wch: 18 },
    { wch: 16 },
    { wch: 14 },
    { wch: 11 },
    { wch: 8 },
    { wch: 12 },
    { wch: 16 },
    { wch: 16 },
    { wch: 17 },
    { wch: 15 },
    { wch: 15 },
    { wch: 14 },
    { wch: 17 },
    { wch: 17 },
    { wch: 24 },
  ];

  finalizeSheetRange(ws, sigRow + 5, 17);
  return ws;
}

function buildAnnualSummarySheet(
  dossier: HoSoKhachHang,
  config: ThongTinBangLuongNam,
  result: KetQuaTinhBangLuongNam
): XLSX.WorkSheet {
  const ws: XLSX.WorkSheet = {};
  const companyName = dossier.doanh_nghiep.ten_cong_ty || dossier.ten_hien_thi || 'DOANH NGHIỆP';
  const mst = dossier.doanh_nghiep.ma_so_doanh_nghiep || '';
  const addr = buildCompanyAddress(dossier);
  const empCount = config.nhan_su.length;
  const monthTotalEr = 8 + empCount; // Total row Excel index on BangLuong_Txx & Luong_T13

  setText(ws, 0, 0, companyName.toUpperCase());
  setText(ws, 1, 0, `MST: ${mst || '...'} · Địa chỉ: ${addr || '...'}`);
  setText(ws, 3, 0, `BẢNG TỔNG HỢP TIỀN LƯƠNG, BẢO HIỂM VÀ THUẾ TNCN NĂM ${config.nam}`);
  setText(
    ws,
    4,
    0,
    `Ngân sách mục tiêu (${config.che_do_muc_tieu === 'TONG_GROSS' ? 'Tổng Gross' : 'Tổng chi phí DN'}): ${Math.round(config.tong_chi_phi_muc_tieu).toLocaleString('vi-VN')} VNĐ`
  );

  // PHẦN I: TỔNG HỢP THEO NHÂN SỰ
  setText(ws, 6, 0, 'I. TỔNG HỢP CẢ NĂM THEO TỪNG NHÂN SỰ');
  const empHeaders = [
    'STT',
    'Mã NV',
    'Họ và tên',
    'Chức danh',
    'Số CCCD',
    'MST cá nhân',
    'Số tháng làm',
    'Tổng công năm',
    'Tổng thu nhập 12T + T13',
    'Lương Tháng 13',
    'BHXH/BHYT/BHTN NLĐ',
    'Thuế TNCN cả năm',
    'Tổng thực lĩnh (Net)',
    'BHXH/BHYT/BHTN DN',
    'Tổng chi phí DN',
  ];
  empHeaders.forEach((h, idx) => setText(ws, 7, idx, h));

  const empStartRow = 8; // Excel Row 9
  const sumAcrossMonths = (colLetter: string, erOnMonthSheet: number, m13Col?: string): string => {
    const terms: string[] = [];
    for (let m = 1; m <= 12; m++) {
      terms.push(`'BangLuong_T${String(m).padStart(2, '0')}'!${colLetter}${erOnMonthSheet}`);
    }
    if (result.month13 && m13Col) {
      terms.push(`'Luong_T13'!${m13Col}${erOnMonthSheet}`);
    }
    return terms.join('+');
  };

  result.byEmployee.forEach((item, idx) => {
    const r = empStartRow + idx;
    const monthEr = 8 + idx; // Data row on BangLuong_Txx / Luong_T13

    setNum(ws, r, 0, idx + 1, '0');
    setText(ws, r, 1, item.emp.ma_nv);
    setText(ws, r, 2, item.emp.ho_ten);
    setText(ws, r, 3, item.emp.chuc_danh);
    setText(ws, r, 4, item.emp.so_cccd);
    setText(ws, r, 5, item.emp.ma_so_thue);
    setNum(ws, r, 6, item.so_thang_lam_viec, '0');
    setFormula(ws, r, 7, sumAcrossMonths('L', monthEr), item.tong_cong_nam, '0.##');
    setFormula(ws, r, 8, sumAcrossMonths('T', monthEr, 'L'), item.tong_thu_nhap);
    if (result.month13) {
      setFormula(ws, r, 9, `'Luong_T13'!L${monthEr}`, item.luong_thang_13);
    } else {
      setNum(ws, r, 9, 0);
    }
    setFormula(ws, r, 10, sumAcrossMonths('U', monthEr), item.tong_bh_nld);
    setFormula(ws, r, 11, sumAcrossMonths('X', monthEr, 'O'), item.tong_thue_tncn);
    setFormula(ws, r, 12, sumAcrossMonths('Y', monthEr, 'P'), item.tong_thuc_linh);
    setFormula(ws, r, 13, sumAcrossMonths('Z', monthEr), item.tong_bh_dn);
    setFormula(ws, r, 14, sumAcrossMonths('AA', monthEr, 'Q'), item.tong_chi_phi_dn);
  });

  const empTotalRow = empStartRow + empCount;
  setText(ws, empTotalRow, 2, 'TỔNG CỘNG THEO NHÂN SỰ');
  if (empCount > 0) {
    const firstEr = empStartRow + 1;
    const lastEr = empStartRow + empCount;
    const empTotals: Array<{ col: number; val: number; fmt?: string }> = [
      { col: 7, val: result.byEmployee.reduce((s, e) => s + e.tong_cong_nam, 0), fmt: '0.##' },
      { col: 8, val: result.grandTotals.tong_thu_nhap },
      { col: 9, val: result.month13?.totals.tong_thu_nhap ?? 0 },
      { col: 10, val: result.grandTotals.tong_bh_nld },
      { col: 11, val: result.grandTotals.tong_thue_tncn },
      { col: 12, val: result.grandTotals.tong_thuc_linh },
      { col: 13, val: result.grandTotals.tong_bh_dn },
      { col: 14, val: result.grandTotals.tong_chi_phi_dn },
    ];
    for (const et of empTotals) {
      const letter = XLSX.utils.encode_col(et.col);
      setFormula(ws, empTotalRow, et.col, `SUM(${letter}${firstEr}:${letter}${lastEr})`, et.val, et.fmt || '#,##0');
    }
  }

  // PHẦN II: TỔNG HỢP THEO TỪNG THÁNG (T1..T12 + T13)
  const monthlyTitleRow = empTotalRow + 3;
  setText(ws, monthlyTitleRow, 0, 'II. TỔNG HỢP QUỸ LƯƠNG THEO TỪNG THÁNG & ĐỐI SOÁT NGÂN SÁCH NĂM');

  const monthHeaders = [
    'STT',
    'Kỳ lương',
    'Công chuẩn',
    'Lương theo công',
    'Tổng phụ cấp',
    'Tổng thu nhập (Gross)',
    'BHXH/BHYT/BHTN NLĐ',
    'Thuế TNCN',
    'Thực lĩnh (Net)',
    'BHXH/BHYT/BHTN DN',
    'Tổng chi phí DN',
  ];
  const monthHeaderRow = monthlyTitleRow + 1;
  monthHeaders.forEach((h, idx) => setText(ws, monthHeaderRow, idx, h));

  const monthStartRow = monthHeaderRow + 1;
  result.months.forEach((mObj, idx) => {
    const r = monthStartRow + idx;
    const sheetName = `BangLuong_T${String(mObj.month).padStart(2, '0')}`;
    setNum(ws, r, 0, idx + 1, '0');
    setText(ws, r, 1, mObj.label);
    setNum(ws, r, 2, mObj.cong_chuan, '0.##');
    setFormula(ws, r, 3, `'${sheetName}'!M${monthTotalEr}`, mObj.totals.luong_theo_cong);
    setFormula(ws, r, 4, `SUM('${sheetName}'!N${monthTotalEr}:R${monthTotalEr})`, mObj.totals.tong_phu_cap + mObj.totals.thuong_them);
    setFormula(ws, r, 5, `'${sheetName}'!T${monthTotalEr}`, mObj.totals.tong_thu_nhap);
    setFormula(ws, r, 6, `'${sheetName}'!U${monthTotalEr}`, mObj.totals.tong_bh_nld);
    setFormula(ws, r, 7, `'${sheetName}'!X${monthTotalEr}`, mObj.totals.thue_tncn);
    setFormula(ws, r, 8, `'${sheetName}'!Y${monthTotalEr}`, mObj.totals.thuc_linh);
    setFormula(ws, r, 9, `'${sheetName}'!Z${monthTotalEr}`, mObj.totals.tong_bh_dn);
    setFormula(ws, r, 10, `'${sheetName}'!AA${monthTotalEr}`, mObj.totals.tong_chi_phi_dn);
  });

  let periodCount = 12;
  if (result.month13) {
    const r = monthStartRow + 12;
    setNum(ws, r, 0, 13, '0');
    setText(ws, r, 1, result.month13.label);
    setNum(ws, r, 2, 12, '0');
    setFormula(ws, r, 3, `'Luong_T13'!J${monthTotalEr}`, result.month13.totals.luong_co_ban);
    setFormula(ws, r, 4, `'Luong_T13'!K${monthTotalEr}`, result.month13.totals.thuong_them);
    setFormula(ws, r, 5, `'Luong_T13'!L${monthTotalEr}`, result.month13.totals.tong_thu_nhap);
    setNum(ws, r, 6, 0);
    setFormula(ws, r, 7, `'Luong_T13'!O${monthTotalEr}`, result.month13.totals.thue_tncn);
    setFormula(ws, r, 8, `'Luong_T13'!P${monthTotalEr}`, result.month13.totals.thuc_linh);
    setNum(ws, r, 9, 0);
    setFormula(ws, r, 10, `'Luong_T13'!Q${monthTotalEr}`, result.month13.totals.tong_chi_phi_dn);
    periodCount = 13;
  }

  const mTotalRow = monthStartRow + periodCount;
  const mFirstEr = monthStartRow + 1;
  const mLastEr = monthStartRow + periodCount;
  setText(ws, mTotalRow, 1, 'TỔNG CỘNG CẢ NĂM');

  const monthlySumValues = [
    { col: 3, val: result.months.reduce((s, m) => s + m.totals.luong_theo_cong, 0) + (result.month13?.totals.luong_co_ban ?? 0) },
    { col: 4, val: result.months.reduce((s, m) => s + m.totals.tong_phu_cap + m.totals.thuong_them, 0) + (result.month13?.totals.thuong_them ?? 0) },
    { col: 5, val: result.grandTotals.tong_thu_nhap },
    { col: 6, val: result.grandTotals.tong_bh_nld },
    { col: 7, val: result.grandTotals.tong_thue_tncn },
    { col: 8, val: result.grandTotals.tong_thuc_linh },
    { col: 9, val: result.grandTotals.tong_bh_dn },
    { col: 10, val: result.grandTotals.tong_chi_phi_dn },
  ];
  for (const ms of monthlySumValues) {
    const letter = XLSX.utils.encode_col(ms.col);
    setFormula(ws, mTotalRow, ms.col, `SUM(${letter}${mFirstEr}:${letter}${mLastEr})`, ms.val);
  }

  const targetRow = mTotalRow + 1;
  const deltaRow = mTotalRow + 2;
  const targetCol = config.che_do_muc_tieu === 'TONG_GROSS' ? 5 : 10;
  const targetColLetter = XLSX.utils.encode_col(targetCol);

  setText(
    ws,
    targetRow,
    1,
    `NGÂN SÁCH MỤC TIÊU NĂM (${config.che_do_muc_tieu === 'TONG_GROSS' ? 'Tổng Gross' : 'Tổng chi phí DN'})`
  );
  setNum(ws, targetRow, targetCol, result.grandTotals.muc_tieu);

  setText(ws, deltaRow, 1, 'CHÊNH LỆCH (THỰC TẾ - MỤC TIÊU)');
  setFormula(
    ws,
    deltaRow,
    targetCol,
    `${targetColLetter}${mTotalRow + 1}-${targetColLetter}${targetRow + 1}`,
    result.grandTotals.chenh_lech
  );

  ws['!merges'] = [
    { s: { r: 3, c: 0 }, e: { r: 3, c: 14 } },
    { s: { r: 4, c: 0 }, e: { r: 4, c: 14 } },
    { s: { r: 6, c: 0 }, e: { r: 6, c: 14 } },
    { s: { r: monthlyTitleRow, c: 0 }, e: { r: monthlyTitleRow, c: 10 } },
  ];

  ws['!cols'] = [
    { wch: 6 },
    { wch: 24 },
    { wch: 24 },
    { wch: 18 },
    { wch: 16 },
    { wch: 17 },
    { wch: 16 },
    { wch: 15 },
    { wch: 18 },
    { wch: 16 },
    { wch: 18 },
    { wch: 16 },
    { wch: 18 },
    { wch: 16 },
    { wch: 18 },
  ];

  finalizeSheetRange(ws, deltaRow + 2, 14);
  return ws;
}

/**
 * Tạo Workbook Excel (.xlsx) đầy đủ công thức sống (dùng được ngay cho cả kiểm thử và tải xuống trình duyệt)
 */
export function buildPayrollExcelWorkbook(
  dossier: HoSoKhachHang,
  config: ThongTinBangLuongNam,
  result: KetQuaTinhBangLuongNam,
  options: { mode: 'FULL_YEAR' | 'SINGLE_MONTH'; month?: number } = { mode: 'FULL_YEAR' }
): XLSX.WorkBook {
  const wb = XLSX.utils.book_new();

  if (options.mode === 'SINGLE_MONTH' && options.month) {
    if (options.month === 13 && result.month13) {
      const ws13 = buildMonth13Sheet(dossier, config, result.month13);
      XLSX.utils.book_append_sheet(wb, ws13, 'Luong_T13');
      return wb;
    }
    const m = Math.max(1, Math.min(12, options.month));
    const tag = String(m).padStart(2, '0');
    const tsName = `ChamCong_T${tag}`;
    const blName = `BangLuong_T${tag}`;
    XLSX.utils.book_append_sheet(wb, buildTimesheetSheet(dossier, config, result, m), tsName);
    XLSX.utils.book_append_sheet(
      wb,
      buildMonthlyPayrollSheet(dossier, config, result.months[m - 1], tsName),
      blName
    );
    return wb;
  }

  // FULL_YEAR: TongHopNam + 12 ChamCong + 12 BangLuong + optional Luong_T13
  XLSX.utils.book_append_sheet(wb, buildAnnualSummarySheet(dossier, config, result), 'TongHopNam');

  for (let m = 1; m <= 12; m++) {
    const tag = String(m).padStart(2, '0');
    const tsName = `ChamCong_T${tag}`;
    const blName = `BangLuong_T${tag}`;
    XLSX.utils.book_append_sheet(wb, buildTimesheetSheet(dossier, config, result, m), tsName);
    XLSX.utils.book_append_sheet(
      wb,
      buildMonthlyPayrollSheet(dossier, config, result.months[m - 1], tsName),
      blName
    );
  }

  if (result.month13) {
    XLSX.utils.book_append_sheet(wb, buildMonth13Sheet(dossier, config, result.month13), 'Luong_T13');
  }

  return wb;
}

export function exportPayrollWorkbookToExcel(
  dossier: HoSoKhachHang,
  config: ThongTinBangLuongNam,
  result: KetQuaTinhBangLuongNam,
  options: { mode: 'FULL_YEAR' | 'SINGLE_MONTH'; month?: number } = { mode: 'FULL_YEAR' }
): void {
  const wb = buildPayrollExcelWorkbook(dossier, config, result, options);
  const rawSlug =
    dossier.doanh_nghiep.ten_viet_tat ||
    dossier.doanh_nghiep.ma_so_doanh_nghiep ||
    dossier.doanh_nghiep.ten_cong_ty ||
    'DoanhNghiep';
  const safeSlug = rawSlug
    .replace(/đ/g, 'd')
    .replace(/Đ/g, 'D')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/[^a-zA-Z0-9]+/g, '_')
    .replace(/^_+|_+$/g, '')
    .slice(0, 36) || 'DoanhNghiep';

  const suffix =
    options.mode === 'SINGLE_MONTH' && options.month
      ? options.month === 13
        ? `LuongThang13_${config.nam}`
        : `ChamCong_BangLuong_T${String(options.month).padStart(2, '0')}_${config.nam}`
      : `BoChamCong_BangLuong_Nam_${config.nam}`;

  XLSX.writeFile(wb, `${safeSlug}_${suffix}.xlsx`);
}

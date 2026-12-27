import * as XLSX from 'xlsx';
import { ChuSoHuuHuongLoiItem, NguoiDaiDienItem, ThanhVienItem } from '../types/dossier';

export interface PersonExcelImportResult<T> {
  items: T[];
  skippedCount: number;
  warnings: string[];
  sourceName: string;
  sheetName: string;
}

export interface ParseMemberExcelOptions {
  vonDieuLe: number;
  menhGiaCoPhan: number;
  defaultThoiHanGop: string;
}

export interface MemberTemplateOptions {
  isCoPhan?: boolean;
  defaultThoiHanGop?: string;
}

function uid(prefix: string): string {
  return `${prefix}_${Date.now()}_${Math.random().toString(36).slice(2, 8)}`;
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
  const chosen = fmt || raw;
  return chosen.replace(/^'+/, '').replace(/\s+/g, ' ').trim();
}

function pad2(n: number): string {
  return String(n).padStart(2, '0');
}

function isValidYmd(y: number, m: number, d: number): boolean {
  if (y < 1900 || y > 2100 || m < 1 || m > 12 || d < 1 || d > 31) return false;
  const dt = new Date(Date.UTC(y, m - 1, d));
  return dt.getUTCFullYear() === y && dt.getUTCMonth() === m - 1 && dt.getUTCDate() === d;
}

function parseExcelDate(rawVal: unknown, formattedVal: unknown): string {
  if (rawVal instanceof Date && !Number.isNaN(rawVal.getTime())) {
    const y = rawVal.getFullYear();
    const m = rawVal.getMonth() + 1;
    const d = rawVal.getDate();
    if (isValidYmd(y, m, d)) return `${y}-${pad2(m)}-${pad2(d)}`;
  }

  if (typeof rawVal === 'number' && Number.isFinite(rawVal) && rawVal > 1000 && rawVal < 100000) {
    const parsed = XLSX.SSF.parse_date_code(rawVal);
    if (parsed && isValidYmd(parsed.y, parsed.m, parsed.d)) {
      return `${parsed.y}-${pad2(parsed.m)}-${pad2(parsed.d)}`;
    }
  }

  const text = cleanText(rawVal, formattedVal);
  if (!text) return '';

  // YYYY-MM-DD, YYYY/MM/DD, YYYY.MM.DD
  const isoMatch = text.match(/^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})/);
  if (isoMatch) {
    const y = Number(isoMatch[1]);
    const m = Number(isoMatch[2]);
    const d = Number(isoMatch[3]);
    if (isValidYmd(y, m, d)) return `${y}-${pad2(m)}-${pad2(d)}`;
  }

  // DD/MM/YYYY, D-M-YYYY, DD.MM.YYYY
  const vnMatch = text.match(/^(\d{1,2})[-/.](\d{1,2})[-/.](\d{2,4})/);
  if (vnMatch) {
    const d = Number(vnMatch[1]);
    const m = Number(vnMatch[2]);
    let y = Number(vnMatch[3]);
    if (y < 100) {
      y += y <= 35 ? 2000 : 1900;
    }
    if (isValidYmd(y, m, d)) return `${y}-${pad2(m)}-${pad2(d)}`;
  }

  return '';
}

function parseNumber(rawVal: unknown, formattedVal: unknown): number | null {
  if (typeof rawVal === 'number' && Number.isFinite(rawVal)) {
    return rawVal;
  }

  const text = cleanText(rawVal, formattedVal);
  if (!text) return null;

  let cleaned = text
    .replace(/đồng|dong|vnd|vnđ|đ|%|cp|co phan|cổ phần/gi, '')
    .replace(/\s+/g, '')
    .trim();

  if (!cleaned) return null;

  const hasDot = cleaned.includes('.');
  const hasComma = cleaned.includes(',');

  if (hasDot && hasComma) {
    if (cleaned.lastIndexOf(',') > cleaned.lastIndexOf('.')) {
      // Vietnamese format: 1.000.000,50
      cleaned = cleaned.replace(/\./g, '').replace(',', '.');
    } else {
      // US format: 1,000,000.50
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

function parsePercentage(rawVal: unknown, formattedVal: unknown): number | null {
  const fmtText = String(formattedVal ?? '').trim();
  // Excel percentage cell (e.g. raw=0.6, formatted="60%")
  if (typeof rawVal === 'number' && Number.isFinite(rawVal) && fmtText.includes('%')) {
    const scaled = Number((rawVal * 100).toFixed(4));
    return Number.isFinite(scaled) ? scaled : null;
  }

  const parsed = parseNumber(rawVal, formattedVal);
  if (parsed === null) return null;
  return Number(parsed.toFixed(4));
}

function extractRawStringPreservingPrecision(rawVal: unknown, formattedVal: unknown): string {
  const fmt = String(formattedVal ?? '').trim();
  if (fmt && !/[eE][+-]?\d+/.test(fmt)) {
    return fmt.replace(/^'+/, '').trim();
  }
  if (typeof rawVal === 'number' && Number.isFinite(rawVal)) {
    return Math.round(rawVal).toString();
  }
  return String(rawVal ?? '').replace(/^'+/, '').trim();
}

function cleanIdNumber(
  rawVal: unknown,
  formattedVal: unknown,
  isOrg: boolean
): { value: string; paddedZero: boolean } {
  const base = extractRawStringPreservingPrecision(rawVal, formattedVal);
  if (!base) return { value: '', paddedZero: false };

  const compact = base.replace(/[\s.-]+/g, '');
  if (/^\d+$/.test(compact)) {
    if (!isOrg && compact.length === 11) {
      return { value: `0${compact}`, paddedZero: true };
    }
    if (isOrg && compact.length === 9) {
      return { value: `0${compact}`, paddedZero: true };
    }
    return { value: compact, paddedZero: false };
  }

  // Passport or alphanumeric ID (e.g. C1234567, P01234567)
  return { value: base.replace(/\s+/g, '').toUpperCase(), paddedZero: false };
}

function cleanPhoneNumber(rawVal: unknown, formattedVal: unknown): string {
  const base = extractRawStringPreservingPrecision(rawVal, formattedVal);
  if (!base) return '';

  let cleaned = base.replace(/[\s.()-]+/g, '');
  if (cleaned.startsWith('+84')) {
    cleaned = `0${cleaned.slice(3)}`;
  } else if (cleaned.startsWith('84') && cleaned.length === 11) {
    cleaned = `0${cleaned.slice(2)}`;
  } else if (/^[35789]\d{8}$/.test(cleaned)) {
    cleaned = `0${cleaned}`;
  }
  return cleaned;
}

function parseGender(value: string, fallback: 'Nam' | 'Nữ' | ''): 'Nam' | 'Nữ' | '' {
  const norm = normalizeHeader(value);
  if (!norm) return fallback;
  if (norm === 'nu' || norm === 'female' || norm === 'f' || norm === 'ba' || norm === '0') {
    return 'Nữ';
  }
  if (norm === 'nam' || norm === 'male' || norm === 'm' || norm === 'ong' || norm === '1') {
    return 'Nam';
  }
  return fallback;
}

function parseEntityType(value: string): 'CA_NHAN' | 'TO_CHUC' {
  const norm = normalizeHeader(value);
  if (
    norm.includes('to chuc') ||
    norm === 'tc' ||
    norm.includes('doanh nghiep') ||
    norm.includes('cong ty') ||
    norm.includes('cty') ||
    norm.includes('phap nhan') ||
    norm.includes('org') ||
    norm.includes('company')
  ) {
    return 'TO_CHUC';
  }
  return 'CA_NHAN';
}

function pickDataSheet(workbook: XLSX.WorkBook): { name: string; sheet: XLSX.WorkSheet } {
  const names = workbook.SheetNames;
  if (!names.length) {
    throw new Error('File Excel không có trang tính (sheet) nào.');
  }

  const nonGuide = names.filter((n) => {
    const norm = normalizeHeader(n);
    return !norm.includes('huong dan') && !norm.includes('guide') && !norm.includes('ghi chu');
  });

  const candidates = nonGuide.length > 0 ? nonGuide : names;
  for (const name of candidates) {
    const sheet = workbook.Sheets[name];
    if (sheet && sheet['!ref']) {
      return { name, sheet };
    }
  }

  const fallbackName = names[0];
  return { name: fallbackName, sheet: workbook.Sheets[fallbackName] };
}

function readDualMatrix(sheet: XLSX.WorkSheet): { rawRows: unknown[][]; fmtRows: unknown[][] } {
  const rawRows = XLSX.utils.sheet_to_json<unknown[]>(sheet, {
    header: 1,
    raw: true,
    defval: '',
  });
  const fmtRows = XLSX.utils.sheet_to_json<unknown[]>(sheet, {
    header: 1,
    raw: false,
    defval: '',
  });
  return { rawRows, fmtRows };
}

function matchHeaderColumns<K extends string>(
  headerRow: unknown[],
  matchers: Record<K, string[]>
): Partial<Record<K, number>> {
  const result: Partial<Record<K, number>> = {};
  const normalizedCells = headerRow.map((cell) => normalizeHeader(cell));
  const usedCols = new Set<number>();

  // Pass 1: exact alias matches
  (Object.keys(matchers) as K[]).forEach((key) => {
    const aliases = matchers[key];
    for (let c = 0; c < normalizedCells.length; c++) {
      if (usedCols.has(c) || !normalizedCells[c]) continue;
      if (aliases.some((alias) => normalizedCells[c] === alias)) {
        result[key] = c;
        usedCols.add(c);
        break;
      }
    }
  });

  // Pass 2: substring matches (longer aliases first)
  (Object.keys(matchers) as K[]).forEach((key) => {
    if (result[key] !== undefined) return;
    const aliases = [...matchers[key]].sort((a, b) => b.length - a.length);
    for (let c = 0; c < normalizedCells.length; c++) {
      if (usedCols.has(c) || !normalizedCells[c]) continue;
      if (aliases.some((alias) => normalizedCells[c].includes(alias))) {
        result[key] = c;
        usedCols.add(c);
        break;
      }
    }
  });

  return result;
}

function findBestHeaderRow<K extends string>(
  rows: unknown[][],
  matchers: Record<K, string[]>,
  requiredKeys: K[]
): { headerRowIndex: number; colMap: Partial<Record<K, number>> } {
  let bestIndex = -1;
  let bestScore = -1;
  let bestMap: Partial<Record<K, number>> = {};

  const maxScan = Math.min(rows.length, 15);
  for (let r = 0; r < maxScan; r++) {
    const row = rows[r] || [];
    const colMap = matchHeaderColumns(row, matchers);
    const matchedCount = Object.keys(colMap).length;
    const hasRequired = requiredKeys.every((k) => colMap[k] !== undefined);
    const score = matchedCount + (hasRequired ? 10 : 0);
    if (matchedCount >= 2 && score > bestScore) {
      bestScore = score;
      bestIndex = r;
      bestMap = colMap;
    }
  }

  return { headerRowIndex: bestIndex, colMap: bestMap };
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
// 1. THÀNH VIÊN / CỔ ĐÔNG — XUẤT MẪU & IMPORT EXCEL
// ============================================================

type MemberColKey =
  | 'loai_chu_the'
  | 'ho_ten'
  | 'gioi_tinh'
  | 'ngay_sinh'
  | 'dan_toc'
  | 'quoc_tich'
  | 'so_dinh_danh'
  | 'ngay_cap_giay_to'
  | 'noi_cap_giay_to'
  | 'dia_chi_thuong_tru'
  | 'dia_chi_lien_lac'
  | 'so_von_gop'
  | 'ty_le_gop_von'
  | 'so_co_phan'
  | 'loai_co_phan'
  | 'loai_tai_san_gop'
  | 'thoi_han_gop'
  | 'nguoi_dai_dien_uy_quyen'
  | 'so_dinh_danh_ndd_uq'
  | 'chuc_vu_ndd_uq'
  | 'ghi_chu';

const MEMBER_COL_MATCHERS: Record<MemberColKey, string[]> = {
  loai_chu_the: ['loai chu the', 'loai thanh vien', 'loai co dong', 'doi tuong', 'phan loai', 'ca nhan to chuc'],
  nguoi_dai_dien_uy_quyen: [
    'nguoi dd theo uy quyen',
    'nguoi dai dien theo uy quyen',
    'nguoi dai dien uy quyen',
    'dai dien uy quyen',
    'ndd uy quyen',
    'nguoi dai dien to chuc',
  ],
  so_dinh_danh_ndd_uq: [
    'so cccd nguoi dd uy quyen',
    'cccd nguoi dd uy quyen',
    'so dinh danh ndd uq',
    'cccd dai dien uy quyen',
    'so dinh danh nguoi dai dien',
  ],
  chuc_vu_ndd_uq: [
    'chuc vu nguoi dd uy quyen',
    'chuc vu ndd uq',
    'chuc danh nguoi dd uy quyen',
    'chuc vu dai dien uy quyen',
  ],
  ho_ten: [
    'ho va ten ten to chuc',
    'ho va ten',
    'ho ten',
    'ten thanh vien',
    'ten co dong',
    'ten to chuc',
    'chu so huu',
    'full name',
    'name',
  ],
  gioi_tinh: ['gioi tinh', 'gender', 'sex', 'phai'],
  ngay_sinh: ['ngay sinh', 'ngay thang nam sinh', 'nam sinh', 'dob', 'date of birth'],
  dan_toc: ['dan toc', 'ethnicity'],
  quoc_tich: ['quoc tich', 'nationality'],
  so_dinh_danh: [
    'so cccd ho chieu msdn',
    'so dinh danh',
    'so dinh danh ca nhan',
    'so cccd',
    'cccd',
    'cmnd',
    'can cuoc',
    'ho chieu',
    'passport',
    'msdn',
    'ma so doanh nghiep',
    'ma so thue',
    'so giay to',
  ],
  ngay_cap_giay_to: ['ngay cap', 'ngay cap giay to', 'ngay cap cccd'],
  noi_cap_giay_to: ['noi cap', 'noi cap giay to', 'co quan cap'],
  dia_chi_thuong_tru: [
    'dia chi thuong tru tru so',
    'dia chi thuong tru',
    'noi thuong tru',
    'ho khau thuong tru',
    'tru so chinh',
    'dia chi tru so',
  ],
  dia_chi_lien_lac: ['dia chi lien lac', 'dia chi lien he', 'cho o hien tai', 'noi o hien tai', 'dia chi'],
  so_von_gop: ['von gop', 'so von gop', 'phan von gop', 'gia tri von gop', 'so tien gop', 'von cam ket'],
  ty_le_gop_von: ['ty le', 'ty le gop von', 'ty le so huu', 'phan tram', 'ti le'],
  so_co_phan: ['so co phan', 'co phan', 'so luong co phan'],
  loai_co_phan: ['loai co phan'],
  loai_tai_san_gop: ['loai tai san gop', 'tai san gop von', 'tai san gop'],
  thoi_han_gop: ['thoi han gop von', 'thoi han gop', 'thoi han thanh toan'],
  ghi_chu: ['ghi chu', 'note', 'notes'],
};

export function downloadMemberExcelTemplate(options?: MemberTemplateOptions): void {
  const isCoPhan = Boolean(options?.isCoPhan);
  const defaultThoiHan =
    options?.defaultThoiHanGop || 'Trong thời hạn 90 ngày kể từ ngày được cấp GCN ĐKDN';

  const headers = [
    'Loại chủ thể',
    'Họ và tên / Tên tổ chức (*)',
    'Giới tính',
    'Ngày sinh (dd/mm/yyyy)',
    'Dân tộc',
    'Quốc tịch',
    'Số CCCD / Hộ chiếu / MSDN (*)',
    'Ngày cấp (dd/mm/yyyy)',
    'Nơi cấp',
    'Địa chỉ thường trú / Trụ sở',
    'Địa chỉ liên lạc',
    'Vốn góp (VNĐ)',
    'Tỷ lệ (%)',
    'Số cổ phần',
    'Loại cổ phần',
    'Loại tài sản góp',
    'Thời hạn góp vốn',
    'Người ĐD theo ủy quyền (nếu là Tổ chức)',
    'Số CCCD người ĐD ủy quyền',
    'Chức vụ người ĐD ủy quyền',
    'Ghi chú',
  ];

  const rows: (string | number)[][] = [
    headers,
    [
      'Cá nhân',
      'NGUYỄN VĂN AN',
      'Nam',
      '15/08/1988',
      'Kinh',
      'Việt Nam',
      '079088012345',
      '10/05/2021',
      'Cục Cảnh sát QLHC về TTXH',
      '120 Nguyễn Đình Chiểu, Phường Xuân Hòa, TP. Hồ Chí Minh',
      '120 Nguyễn Đình Chiểu, Phường Xuân Hòa, TP. Hồ Chí Minh',
      600000000,
      60,
      isCoPhan ? 60000 : 0,
      isCoPhan ? 'Cổ phần phổ thông' : '',
      'Đồng Việt Nam',
      defaultThoiHan,
      '',
      '',
      '',
      '',
    ],
    [
      'Cá nhân',
      'TRẦN THỊ BÌNH',
      'Nữ',
      '22/11/1992',
      'Kinh',
      'Việt Nam',
      '001192056789',
      '18/09/2022',
      'Cục Cảnh sát QLHC về TTXH',
      '45 Lê Lợi, Phường Sài Gòn, TP. Hồ Chí Minh',
      '45 Lê Lợi, Phường Sài Gòn, TP. Hồ Chí Minh',
      400000000,
      40,
      isCoPhan ? 40000 : 0,
      isCoPhan ? 'Cổ phần phổ thông' : '',
      'Đồng Việt Nam',
      defaultThoiHan,
      '',
      '',
      '',
      '',
    ],
    [
      'Tổ chức',
      'CÔNG TY TNHH ĐẦU TƯ MẪU MINH HỌA',
      '',
      '',
      '',
      'Việt Nam',
      '0316999888',
      '05/03/2020',
      'Phòng Đăng ký kinh doanh TP. Hồ Chí Minh',
      '88 Đồng Khởi, Phường Sài Gòn, TP. Hồ Chí Minh',
      '88 Đồng Khởi, Phường Sài Gòn, TP. Hồ Chí Minh',
      0,
      0,
      0,
      '',
      'Đồng Việt Nam',
      defaultThoiHan,
      'LÊ HOÀNG NAM',
      '079085099887',
      'Giám đốc',
      'Xóa dòng ví dụ này nếu công ty không có thành viên tổ chức',
    ],
  ];

  const ws = XLSX.utils.aoa_to_sheet(rows);
  forceTextColumns(ws, [3, 6, 7, 18], rows.length);
  ws['!cols'] = [
    { wch: 14 },
    { wch: 32 },
    { wch: 10 },
    { wch: 20 },
    { wch: 10 },
    { wch: 14 },
    { wch: 24 },
    { wch: 18 },
    { wch: 28 },
    { wch: 42 },
    { wch: 42 },
    { wch: 18 },
    { wch: 12 },
    { wch: 14 },
    { wch: 20 },
    { wch: 18 },
    { wch: 36 },
    { wch: 28 },
    { wch: 22 },
    { wch: 20 },
    { wch: 28 },
  ];

  const guideRows = [
    ['HƯỚNG DẪN NHẬP FILE EXCEL — THÀNH VIÊN / CỔ ĐÔNG'],
    ['1. Cột bắt buộc: "Họ và tên / Tên tổ chức (*)". Các dòng trống sẽ tự động bỏ qua.'],
    ['2. Cột "Loại chủ thể": nhập "Cá nhân" hoặc "Tổ chức" (để trống hệ thống mặc định là Cá nhân).'],
    ['3. Định dạng ngày: nhập theo dạng dd/mm/yyyy (ví dụ: 15/08/1988) hoặc định dạng Date của Excel.'],
    ['4. Số CCCD (12 số) / MSDN (10 số): giữ nguyên dạng Text để không bị mất số 0 ở đầu. Nếu bị mất số 0 đầu, hệ thống vẫn tự động khôi phục.'],
    ['5. Vốn góp / Tỷ lệ (%) / Số cổ phần: chỉ cần nhập 1 trong 3 chỉ tiêu, hệ thống sẽ tự tính các chỉ tiêu còn lại dựa theo Vốn điều lệ & Mệnh giá cổ phần của hồ sơ.'],
    ['6. Địa chỉ liên lạc: nếu để trống, hệ thống tự sao chép từ Địa chỉ thường trú / Trụ sở.'],
    ['7. Trước khi import hồ sơ thật, hãy xóa các dòng ví dụ mẫu ở sheet "ThanhVien_CoDong".'],
  ];
  const wsGuide = XLSX.utils.aoa_to_sheet(guideRows);
  wsGuide['!cols'] = [{ wch: 105 }];

  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'ThanhVien_CoDong');
  XLSX.utils.book_append_sheet(wb, wsGuide, 'HuongDan');
  XLSX.writeFile(wb, 'Mau_Import_ThanhVien_CoDong.xlsx');
}

export async function parseMembersFromExcel(
  file: File,
  options: ParseMemberExcelOptions
): Promise<PersonExcelImportResult<ThanhVienItem>> {
  const buffer = await file.arrayBuffer();
  const workbook = XLSX.read(buffer, { type: 'array', cellDates: false });
  const { name: sheetName, sheet } = pickDataSheet(workbook);
  const { rawRows, fmtRows } = readDualMatrix(sheet);

  const { headerRowIndex, colMap } = findBestHeaderRow<MemberColKey>(
    fmtRows,
    MEMBER_COL_MATCHERS,
    ['ho_ten']
  );

  if (headerRowIndex === -1 || colMap.ho_ten === undefined) {
    throw new Error(
      'Không nhận diện được dòng tiêu đề (cần tối thiểu cột "Họ và tên / Tên tổ chức"). Vui lòng tải file mẫu Excel và nhập đúng cấu trúc cột.'
    );
  }

  const items: ThanhVienItem[] = [];
  const warnings: string[] = [];
  let skippedCount = 0;
  let paddedIdCount = 0;

  const vonDieuLe = Math.max(0, options.vonDieuLe || 0);
  const menhGia = options.menhGiaCoPhan > 0 ? options.menhGiaCoPhan : 10000;
  const defaultThoiHan =
    options.defaultThoiHanGop || 'Trong thời hạn 90 ngày kể từ ngày được cấp GCN ĐKDN';

  const getCell = (rowIndex: number, key: MemberColKey): { raw: unknown; fmt: unknown } => {
    const col = colMap[key];
    if (col === undefined) return { raw: '', fmt: '' };
    return {
      raw: rawRows[rowIndex]?.[col] ?? '',
      fmt: fmtRows[rowIndex]?.[col] ?? '',
    };
  };

  for (let r = headerRowIndex + 1; r < Math.max(rawRows.length, fmtRows.length); r++) {
    const nameCell = getCell(r, 'ho_ten');
    const hoTen = cleanText(nameCell.raw, nameCell.fmt);

    const idCellRaw = getCell(r, 'so_dinh_danh');
    const anyIdText = cleanText(idCellRaw.raw, idCellRaw.fmt);

    // Skip completely empty rows or summary rows like "Tổng cộng"
    if (!hoTen && !anyIdText) {
      continue;
    }
    const normName = normalizeHeader(hoTen);
    if (normName === 'tong cong' || normName === 'tong' || normName === 'total') {
      continue;
    }
    if (!hoTen) {
      skippedCount++;
      warnings.push(`Dòng ${r + 1}: thiếu Họ và tên / Tên tổ chức nên đã bỏ qua.`);
      continue;
    }

    const typeCell = getCell(r, 'loai_chu_the');
    const loaiChuThe = parseEntityType(cleanText(typeCell.raw, typeCell.fmt));
    const isOrg = loaiChuThe === 'TO_CHUC';

    const genderCell = getCell(r, 'gioi_tinh');
    const gioiTinh = isOrg ? '' : parseGender(cleanText(genderCell.raw, genderCell.fmt), 'Nam');

    const dobCell = getCell(r, 'ngay_sinh');
    const ngaySinhRawText = cleanText(dobCell.raw, dobCell.fmt);
    const ngaySinh = isOrg ? '' : parseExcelDate(dobCell.raw, dobCell.fmt);
    if (!isOrg && ngaySinhRawText && !ngaySinh) {
      warnings.push(`Dòng ${r + 1} (${hoTen}): Ngày sinh "${ngaySinhRawText}" không đúng định dạng dd/mm/yyyy.`);
    }

    const danTocCell = getCell(r, 'dan_toc');
    const danTocText = cleanText(danTocCell.raw, danTocCell.fmt);
    const danToc = isOrg ? '' : danTocText || 'Kinh';

    const quocTichCell = getCell(r, 'quoc_tich');
    const quocTich = cleanText(quocTichCell.raw, quocTichCell.fmt) || 'Việt Nam';

    const cleanedId = cleanIdNumber(idCellRaw.raw, idCellRaw.fmt, isOrg);
    if (cleanedId.paddedZero) paddedIdCount++;

    const ngayCapCell = getCell(r, 'ngay_cap_giay_to');
    const ngayCapRawText = cleanText(ngayCapCell.raw, ngayCapCell.fmt);
    const ngayCapGiayTo = parseExcelDate(ngayCapCell.raw, ngayCapCell.fmt);
    if (ngayCapRawText && !ngayCapGiayTo) {
      warnings.push(`Dòng ${r + 1} (${hoTen}): Ngày cấp "${ngayCapRawText}" không đúng định dạng dd/mm/yyyy.`);
    }

    const noiCapCell = getCell(r, 'noi_cap_giay_to');
    const noiCapGiayTo =
      cleanText(noiCapCell.raw, noiCapCell.fmt) ||
      (isOrg ? 'Phòng Đăng ký kinh doanh' : 'Bộ Công an');

    const thuongTruCell = getCell(r, 'dia_chi_thuong_tru');
    const lienLacCell = getCell(r, 'dia_chi_lien_lac');
    const thuongTruRaw = cleanText(thuongTruCell.raw, thuongTruCell.fmt);
    const lienLacRaw = cleanText(lienLacCell.raw, lienLacCell.fmt);
    const diaChiThuongTru = thuongTruRaw || lienLacRaw;
    const diaChiLienLac = lienLacRaw || thuongTruRaw;

    const vonCell = getCell(r, 'so_von_gop');
    const tyLeCell = getCell(r, 'ty_le_gop_von');
    const cpCell = getCell(r, 'so_co_phan');

    const parsedVon = parseNumber(vonCell.raw, vonCell.fmt);
    const parsedTyLe = parsePercentage(tyLeCell.raw, tyLeCell.fmt);
    const parsedCp = parseNumber(cpCell.raw, cpCell.fmt);

    let soVonGop = parsedVon !== null && parsedVon > 0 ? Math.round(parsedVon) : 0;
    let tyLeGopVon = parsedTyLe !== null && parsedTyLe > 0 ? Number(parsedTyLe.toFixed(2)) : 0;
    let soCoPhan = parsedCp !== null && parsedCp > 0 ? Math.round(parsedCp) : 0;

    if (soVonGop > 0) {
      if (tyLeGopVon === 0 && vonDieuLe > 0) {
        tyLeGopVon = Number(((soVonGop / vonDieuLe) * 100).toFixed(2));
      }
      if (soCoPhan === 0 && menhGia > 0) {
        soCoPhan = Math.round(soVonGop / menhGia);
      }
    } else if (tyLeGopVon > 0 && vonDieuLe > 0) {
      soVonGop = Math.round((vonDieuLe * tyLeGopVon) / 100);
      if (soCoPhan === 0 && menhGia > 0) {
        soCoPhan = Math.round(soVonGop / menhGia);
      }
    } else if (soCoPhan > 0 && menhGia > 0) {
      soVonGop = soCoPhan * menhGia;
      if (vonDieuLe > 0) {
        tyLeGopVon = Number(((soVonGop / vonDieuLe) * 100).toFixed(2));
      }
    }

    const loaiCpCell = getCell(r, 'loai_co_phan');
    const loaiCoPhan = cleanText(loaiCpCell.raw, loaiCpCell.fmt) || 'Cổ phần phổ thông';

    const taiSanCell = getCell(r, 'loai_tai_san_gop');
    const loaiTaiSanGop = cleanText(taiSanCell.raw, taiSanCell.fmt) || 'Đồng Việt Nam';

    const thoiHanCell = getCell(r, 'thoi_han_gop');
    const thoiHanGop = cleanText(thoiHanCell.raw, thoiHanCell.fmt) || defaultThoiHan;

    const nddUqCell = getCell(r, 'nguoi_dai_dien_uy_quyen');
    const nguoiDaiDienUyQuyen = isOrg ? cleanText(nddUqCell.raw, nddUqCell.fmt) : '';

    const idNddUqCell = getCell(r, 'so_dinh_danh_ndd_uq');
    const cleanedNddUqId = isOrg ? cleanIdNumber(idNddUqCell.raw, idNddUqCell.fmt, false) : { value: '', paddedZero: false };
    if (cleanedNddUqId.paddedZero) paddedIdCount++;

    const chucVuUqCell = getCell(r, 'chuc_vu_ndd_uq');
    const chucVuNddUq = isOrg ? cleanText(chucVuUqCell.raw, chucVuUqCell.fmt) : '';

    const ghiChuCell = getCell(r, 'ghi_chu');
    const ghiChu = cleanText(ghiChuCell.raw, ghiChuCell.fmt);

    items.push({
      id: uid('tv'),
      loai_chu_the: loaiChuThe,
      ho_ten: hoTen,
      ngay_sinh: ngaySinh,
      gioi_tinh: gioiTinh,
      dan_toc: danToc,
      quoc_tich: quocTich,
      so_dinh_danh: cleanedId.value,
      ngay_cap_giay_to: ngayCapGiayTo,
      noi_cap_giay_to: noiCapGiayTo,
      dia_chi_thuong_tru: diaChiThuongTru,
      dia_chi_lien_lac: diaChiLienLac,
      nguoi_dai_dien_uy_quyen: nguoiDaiDienUyQuyen,
      so_dinh_danh_ndd_uq: cleanedNddUqId.value,
      chuc_vu_ndd_uq: chucVuNddUq,
      so_von_gop: soVonGop,
      so_co_phan: soCoPhan,
      loai_co_phan: loaiCoPhan,
      ty_le_gop_von: tyLeGopVon,
      loai_tai_san_gop: loaiTaiSanGop,
      thoi_han_gop: thoiHanGop,
      ghi_chu: ghiChu,
    });
  }

  if (items.length === 0) {
    throw new Error('Không tìm thấy dòng dữ liệu thành viên/cổ đông hợp lệ nào trong file Excel.');
  }

  if (paddedIdCount > 0) {
    warnings.unshift(
      `Đã tự động khôi phục số 0 ở đầu cho ${paddedIdCount} mã CCCD/MSDN bị Excel chuyển sang dạng số.`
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
// 2. NGƯỜI ĐẠI DIỆN THEO PHÁP LUẬT — XUẤT MẪU & IMPORT EXCEL
// ============================================================

type RepColKey =
  | 'ho_ten'
  | 'chuc_danh'
  | 'gioi_tinh'
  | 'ngay_sinh'
  | 'dan_toc'
  | 'quoc_tich'
  | 'so_dinh_danh'
  | 'dia_chi_thuong_tru'
  | 'dia_chi_lien_lac'
  | 'dien_thoai'
  | 'email';

const REP_COL_MATCHERS: Record<RepColKey, string[]> = {
  ho_ten: [
    'ho va ten',
    'ho ten',
    'ten nguoi dai dien',
    'nguoi dai dien',
    'full name',
    'name',
  ],
  chuc_danh: ['chuc danh', 'chuc vu', 'title', 'position'],
  gioi_tinh: ['gioi tinh', 'gender', 'sex', 'phai'],
  ngay_sinh: ['ngay sinh', 'ngay thang nam sinh', 'nam sinh', 'dob', 'date of birth'],
  dan_toc: ['dan toc', 'ethnicity'],
  quoc_tich: ['quoc tich', 'nationality'],
  so_dinh_danh: [
    'so cccd ho chieu',
    'so dinh danh ca nhan',
    'so dinh danh',
    'so cccd',
    'cccd',
    'cmnd',
    'can cuoc',
    'ho chieu',
    'passport',
    'so giay to',
  ],
  dia_chi_thuong_tru: ['dia chi thuong tru', 'noi thuong tru', 'ho khau thuong tru'],
  dia_chi_lien_lac: ['dia chi lien lac', 'dia chi lien he', 'cho o hien tai', 'noi o hien tai', 'dia chi'],
  dien_thoai: ['so dien thoai', 'dien thoai', 'sdt', 'phone', 'mobile', 'tel'],
  email: ['email', 'thu dien tu', 'dia chi email', 'mail'],
};

export function downloadRepresentativeExcelTemplate(): void {
  const headers = [
    'Họ và tên (*)',
    'Chức danh',
    'Giới tính',
    'Ngày sinh (dd/mm/yyyy)',
    'Dân tộc',
    'Quốc tịch',
    'Số CCCD / Hộ chiếu (*)',
    'Địa chỉ thường trú',
    'Địa chỉ liên lạc',
    'Số điện thoại',
    'Email',
  ];

  const rows: string[][] = [
    headers,
    [
      'NGUYỄN VĂN AN',
      'Giám đốc',
      'Nam',
      '15/08/1988',
      'Kinh',
      'Việt Nam',
      '079088012345',
      '120 Nguyễn Đình Chiểu, Phường Xuân Hòa, TP. Hồ Chí Minh',
      '120 Nguyễn Đình Chiểu, Phường Xuân Hòa, TP. Hồ Chí Minh',
      '0909123456',
      'nguyenvanan@congty.vn',
    ],
    [
      'TRẦN THỊ BÌNH',
      'Tổng Giám đốc',
      'Nữ',
      '22/11/1992',
      'Kinh',
      'Việt Nam',
      '001192056789',
      '45 Lê Lợi, Phường Sài Gòn, TP. Hồ Chí Minh',
      '45 Lê Lợi, Phường Sài Gòn, TP. Hồ Chí Minh',
      '0918654321',
      'tranthibinh@congty.vn',
    ],
  ];

  const ws = XLSX.utils.aoa_to_sheet(rows);
  forceTextColumns(ws, [3, 6, 9], rows.length);
  ws['!cols'] = [
    { wch: 28 },
    { wch: 22 },
    { wch: 10 },
    { wch: 20 },
    { wch: 10 },
    { wch: 14 },
    { wch: 22 },
    { wch: 42 },
    { wch: 42 },
    { wch: 16 },
    { wch: 26 },
  ];

  const guideRows = [
    ['HƯỚNG DẪN NHẬP FILE EXCEL — NGƯỜI ĐẠI DIỆN THEO PHÁP LUẬT'],
    ['1. Cột bắt buộc: "Họ và tên (*)". Các dòng trống sẽ tự động bỏ qua.'],
    ['2. Cột "Chức danh": ví dụ Giám đốc, Tổng Giám đốc, Chủ tịch HĐTV, Chủ tịch HĐQT (để trống mặc định là Giám đốc).'],
    ['3. Định dạng ngày sinh: dd/mm/yyyy (ví dụ: 15/08/1988) hoặc định dạng Date của Excel.'],
    ['4. Số CCCD (12 số) và Số điện thoại: nên giữ định dạng Text để không mất số 0 đầu. Nếu bị mất số 0 đầu, hệ thống vẫn tự động khôi phục.'],
    ['5. Địa chỉ liên lạc: nếu để trống, hệ thống tự sao chép từ Địa chỉ thường trú.'],
    ['6. Trước khi import hồ sơ thật, hãy xóa các dòng ví dụ mẫu ở sheet "NguoiDaiDien".'],
  ];
  const wsGuide = XLSX.utils.aoa_to_sheet(guideRows);
  wsGuide['!cols'] = [{ wch: 105 }];

  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'NguoiDaiDien');
  XLSX.utils.book_append_sheet(wb, wsGuide, 'HuongDan');
  XLSX.writeFile(wb, 'Mau_Import_NguoiDaiDien.xlsx');
}

export async function parseRepresentativesFromExcel(
  file: File
): Promise<PersonExcelImportResult<NguoiDaiDienItem>> {
  const buffer = await file.arrayBuffer();
  const workbook = XLSX.read(buffer, { type: 'array', cellDates: false });
  const { name: sheetName, sheet } = pickDataSheet(workbook);
  const { rawRows, fmtRows } = readDualMatrix(sheet);

  const { headerRowIndex, colMap } = findBestHeaderRow<RepColKey>(
    fmtRows,
    REP_COL_MATCHERS,
    ['ho_ten']
  );

  if (headerRowIndex === -1 || colMap.ho_ten === undefined) {
    throw new Error(
      'Không nhận diện được dòng tiêu đề (cần tối thiểu cột "Họ và tên"). Vui lòng tải file mẫu Excel và nhập đúng cấu trúc cột.'
    );
  }

  const items: NguoiDaiDienItem[] = [];
  const warnings: string[] = [];
  let skippedCount = 0;
  let paddedIdCount = 0;

  const getCell = (rowIndex: number, key: RepColKey): { raw: unknown; fmt: unknown } => {
    const col = colMap[key];
    if (col === undefined) return { raw: '', fmt: '' };
    return {
      raw: rawRows[rowIndex]?.[col] ?? '',
      fmt: fmtRows[rowIndex]?.[col] ?? '',
    };
  };

  for (let r = headerRowIndex + 1; r < Math.max(rawRows.length, fmtRows.length); r++) {
    const nameCell = getCell(r, 'ho_ten');
    const hoTen = cleanText(nameCell.raw, nameCell.fmt);

    const idCell = getCell(r, 'so_dinh_danh');
    const anyIdText = cleanText(idCell.raw, idCell.fmt);

    if (!hoTen && !anyIdText) {
      continue;
    }
    const normName = normalizeHeader(hoTen);
    if (normName === 'tong cong' || normName === 'tong' || normName === 'total') {
      continue;
    }
    if (!hoTen) {
      skippedCount++;
      warnings.push(`Dòng ${r + 1}: thiếu Họ và tên nên đã bỏ qua.`);
      continue;
    }

    const chucDanhCell = getCell(r, 'chuc_danh');
    const chucDanh = cleanText(chucDanhCell.raw, chucDanhCell.fmt) || 'Giám đốc';

    const genderCell = getCell(r, 'gioi_tinh');
    const parsedGender = parseGender(cleanText(genderCell.raw, genderCell.fmt), 'Nam');
    const gioiTinh: 'Nam' | 'Nữ' = parsedGender === 'Nữ' ? 'Nữ' : 'Nam';

    const dobCell = getCell(r, 'ngay_sinh');
    const ngaySinhRawText = cleanText(dobCell.raw, dobCell.fmt);
    const ngaySinh = parseExcelDate(dobCell.raw, dobCell.fmt);
    if (ngaySinhRawText && !ngaySinh) {
      warnings.push(`Dòng ${r + 1} (${hoTen}): Ngày sinh "${ngaySinhRawText}" không đúng định dạng dd/mm/yyyy.`);
    }

    const danTocCell = getCell(r, 'dan_toc');
    const danToc = cleanText(danTocCell.raw, danTocCell.fmt) || 'Kinh';

    const quocTichCell = getCell(r, 'quoc_tich');
    const quocTich = cleanText(quocTichCell.raw, quocTichCell.fmt) || 'Việt Nam';

    const cleanedId = cleanIdNumber(idCell.raw, idCell.fmt, false);
    if (cleanedId.paddedZero) paddedIdCount++;

    const thuongTruCell = getCell(r, 'dia_chi_thuong_tru');
    const lienLacCell = getCell(r, 'dia_chi_lien_lac');
    const thuongTruRaw = cleanText(thuongTruCell.raw, thuongTruCell.fmt);
    const lienLacRaw = cleanText(lienLacCell.raw, lienLacCell.fmt);
    const diaChiThuongTru = thuongTruRaw || lienLacRaw;
    const diaChiLienLac = lienLacRaw || thuongTruRaw;

    const phoneCell = getCell(r, 'dien_thoai');
    const dienThoai = cleanPhoneNumber(phoneCell.raw, phoneCell.fmt);

    const emailCell = getCell(r, 'email');
    const email = cleanText(emailCell.raw, emailCell.fmt);

    items.push({
      id: uid('ndd'),
      ho_ten: hoTen,
      chuc_danh: chucDanh,
      gioi_tinh: gioiTinh,
      ngay_sinh: ngaySinh,
      dan_toc: danToc,
      quoc_tich: quocTich,
      so_dinh_danh: cleanedId.value,
      dia_chi_thuong_tru: diaChiThuongTru,
      dia_chi_lien_lac: diaChiLienLac,
      dien_thoai: dienThoai,
      email,
    });
  }

  if (items.length === 0) {
    throw new Error('Không tìm thấy dòng dữ liệu người đại diện hợp lệ nào trong file Excel.');
  }

  if (paddedIdCount > 0) {
    warnings.unshift(
      `Đã tự động khôi phục số 0 ở đầu cho ${paddedIdCount} số CCCD bị Excel chuyển sang dạng số.`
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
// 3. CHỦ SỞ HỮU HƯỞNG LỢI — XUẤT MẪU & IMPORT EXCEL
// ============================================================

type BeneficialOwnerColKey =
  | 'ho_ten'
  | 'gioi_tinh'
  | 'ngay_sinh'
  | 'dan_toc'
  | 'quoc_tich'
  | 'so_dinh_danh'
  | 'ngay_cap_giay_to'
  | 'noi_cap_giay_to'
  | 'dia_chi_lien_lac'
  | 'ty_le_so_huu_truc_tiep'
  | 'ty_le_so_huu_gian_tiep'
  | 'quyen_chi_phoi'
  | 'nhom_quan_he'
  | 'kiem_soat_doanh_nghiep'
  | 'nguoi_quan_ly_dn';

const CSH_COL_MATCHERS: Record<BeneficialOwnerColKey, string[]> = {
  ho_ten: [
    'ho va ten chu so huu huong loi',
    'ho ten chu so huu huong loi',
    'ten chu so huu huong loi',
    'chu so huu huong loi',
    'ho va ten',
    'ho ten',
    'full name',
    'name',
  ],
  gioi_tinh: ['gioi tinh', 'gender', 'sex', 'phai'],
  ngay_sinh: ['ngay sinh', 'ngay thang nam sinh', 'nam sinh', 'dob', 'date of birth'],
  dan_toc: ['dan toc', 'ethnicity'],
  quoc_tich: ['quoc tich', 'nationality'],
  so_dinh_danh: [
    'so cccd ho chieu',
    'so dinh danh ca nhan',
    'so dinh danh',
    'so cccd',
    'cccd',
    'cmnd',
    'can cuoc',
    'ho chieu',
    'passport',
    'so giay to',
  ],
  ngay_cap_giay_to: ['ngay cap giay to', 'ngay cap cccd', 'ngay cap', 'issue date'],
  noi_cap_giay_to: [
    'co quan cap giay to',
    'co quan cap',
    'noi cap giay to',
    'noi cap cccd',
    'noi cap',
    'issuing authority',
  ],
  dia_chi_lien_lac: [
    'dia chi lien lac',
    'dia chi lien he',
    'cho o hien tai',
    'noi o hien tai',
    'dia chi thuong tru',
    'noi thuong tru',
    'dia chi',
  ],
  ty_le_so_huu_truc_tiep: [
    'so huu truc tiep',
    'ty le so huu truc tiep',
    'ti le so huu truc tiep',
    'truc tiep',
    'ty le so huu',
    'ty le',
  ],
  ty_le_so_huu_gian_tiep: [
    'so huu gian tiep',
    'ty le so huu gian tiep',
    'ti le so huu gian tiep',
    'gian tiep',
  ],
  quyen_chi_phoi: [
    'tieu chi xac dinh quyen chi phoi',
    'tieu chi xac dinh',
    'quyen chi phoi',
    'tieu chi',
    'ly do xac dinh',
  ],
  nhom_quan_he: [
    'nhom quan he gia dinh hop dong',
    'nhom quan he gia dinh',
    'nhom quan he',
    'quan he gia dinh',
    'cot 16',
  ],
  kiem_soat_doanh_nghiep: [
    'kiem soat doanh nghiep',
    'kiem soat dn',
    'quyen kiem soat',
    'cot 17',
  ],
  nguoi_quan_ly_dn: [
    'nguoi quan ly doanh nghiep',
    'nguoi quan ly dn',
    'nguoi quan ly',
    'chuc danh quan ly',
    'cot 18',
  ],
};

function clampPercent(val: number | null): number {
  if (val === null || !Number.isFinite(val)) return 0;
  return Number(Math.min(100, Math.max(0, val)).toFixed(2));
}

function buildDefaultControlCriteria(direct: number, indirect: number): string {
  if (direct >= 25 && indirect > 0) {
    return `Sở hữu trực tiếp ${direct}% và gián tiếp ${indirect}% vốn điều lệ`;
  }
  if (direct >= 25) {
    return 'Sở hữu trực tiếp từ 25% vốn điều lệ trở lên';
  }
  if (indirect >= 25) {
    return 'Sở hữu gián tiếp từ 25% vốn điều lệ trở lên';
  }
  if (direct + indirect >= 25) {
    return 'Sở hữu trực tiếp và gián tiếp từ 25% vốn điều lệ trở lên';
  }
  return 'Có quyền chi phối doanh nghiệp theo quy định của Luật Doanh nghiệp';
}

export function downloadBeneficialOwnerExcelTemplate(): void {
  const headers = [
    'Họ và tên (*)',
    'Giới tính',
    'Ngày sinh (dd/mm/yyyy)',
    'Dân tộc',
    'Quốc tịch',
    'Số CCCD / Hộ chiếu (*)',
    'Ngày cấp (dd/mm/yyyy)',
    'Cơ quan cấp',
    'Địa chỉ liên lạc',
    'Sở hữu trực tiếp (%)',
    'Sở hữu gián tiếp (%)',
    'Tiêu chí xác định quyền chi phối',
    'Nhóm quan hệ gia đình / hợp đồng (Cột 16)',
    'Kiểm soát doanh nghiệp (Cột 17)',
    'Người quản lý doanh nghiệp (Cột 18)',
  ];

  const rows: (string | number)[][] = [
    headers,
    [
      'NGUYỄN ANH TUẤN',
      'Nam',
      '07/05/1970',
      'Kinh',
      'Việt Nam',
      '079070024027',
      '11/01/2023',
      'Cục Cảnh sát quản lý hành chính về trật tự xã hội',
      '107/8 Đường 38, Phường Hiệp Bình, Thành Phố Hồ Chí Minh, Việt Nam',
      60,
      0,
      'Sở hữu trực tiếp từ 25% vốn điều lệ trở lên',
      '',
      '',
      '',
    ],
    [
      'TRẦN VĂN TUẤN',
      'Nam',
      '13/05/1995',
      'Kinh',
      'Việt Nam',
      '036095003229',
      '07/03/2022',
      'Cục Cảnh sát quản lý hành chính về trật tự xã hội',
      'Xóm 21, Xã Giao Hòa, Tỉnh Ninh Bình, Việt Nam',
      40,
      0,
      'Sở hữu trực tiếp từ 25% vốn điều lệ trở lên',
      '',
      '',
      '',
    ],
  ];

  const ws = XLSX.utils.aoa_to_sheet(rows);
  forceTextColumns(ws, [2, 5, 6], rows.length);
  ws['!cols'] = [
    { wch: 26 },
    { wch: 10 },
    { wch: 20 },
    { wch: 10 },
    { wch: 14 },
    { wch: 20 },
    { wch: 20 },
    { wch: 42 },
    { wch: 46 },
    { wch: 20 },
    { wch: 20 },
    { wch: 40 },
    { wch: 32 },
    { wch: 28 },
    { wch: 28 },
  ];

  const guideRows = [
    ['HƯỚNG DẪN NHẬP FILE EXCEL — MẪU SỐ 10 - DANH SÁCH CHỦ SỞ HỮU HƯỞNG LỢI CỦA DOANH NGHIỆP'],
    ['1. Cột bắt buộc: "Họ và tên (*)". Các dòng trống sẽ tự động bỏ qua.'],
    ['2. Định dạng ngày sinh và ngày cấp: dd/mm/yyyy (ví dụ: 07/05/1970) hoặc định dạng Date của Excel.'],
    ['3. Số CCCD (12 số) / Hộ chiếu: giữ định dạng Text để không bị mất số 0 đầu. Nếu bị mất số 0 đầu, hệ thống tự động khôi phục.'],
    ['4. Ngày cấp & Cơ quan cấp: sẽ được ghép 3 dòng chuẩn vào Cột 5 của mẫu Danh sách CSH hưởng lợi.'],
    ['5. Sở hữu trực tiếp (%) & Sở hữu gián tiếp (%): nhập số từ 0 đến 100 (giá trị 0 sẽ để trống trên mẫu Word).'],
    ['6. Ba cột cuối (Cột 16, 17, 18) có thể để trống nếu CSH hưởng lợi xác định theo tỷ lệ sở hữu vốn.'],
    ['7. Trước khi import hồ sơ thật, hãy xóa các dòng ví dụ mẫu ở sheet "ChuSoHuuHuongLoi".'],
  ];
  const wsGuide = XLSX.utils.aoa_to_sheet(guideRows);
  wsGuide['!cols'] = [{ wch: 108 }];

  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'ChuSoHuuHuongLoi');
  XLSX.utils.book_append_sheet(wb, wsGuide, 'HuongDan');
  XLSX.writeFile(wb, 'Mau_Import_CSH_HuongLoi.xlsx');
}

export async function parseBeneficialOwnersFromExcel(
  file: File
): Promise<PersonExcelImportResult<ChuSoHuuHuongLoiItem>> {
  const buffer = await file.arrayBuffer();
  const workbook = XLSX.read(buffer, { type: 'array', cellDates: false });
  const { name: sheetName, sheet } = pickDataSheet(workbook);
  const { rawRows, fmtRows } = readDualMatrix(sheet);

  const { headerRowIndex, colMap } = findBestHeaderRow<BeneficialOwnerColKey>(
    fmtRows,
    CSH_COL_MATCHERS,
    ['ho_ten']
  );

  if (headerRowIndex === -1 || colMap.ho_ten === undefined) {
    throw new Error(
      'Không nhận diện được dòng tiêu đề (cần tối thiểu cột "Họ và tên"). Vui lòng tải file mẫu Excel và nhập đúng cấu trúc cột.'
    );
  }

  const items: ChuSoHuuHuongLoiItem[] = [];
  const warnings: string[] = [];
  let skippedCount = 0;
  let paddedIdCount = 0;

  const getCell = (
    rowIndex: number,
    key: BeneficialOwnerColKey
  ): { raw: unknown; fmt: unknown } => {
    const col = colMap[key];
    if (col === undefined) return { raw: '', fmt: '' };
    return {
      raw: rawRows[rowIndex]?.[col] ?? '',
      fmt: fmtRows[rowIndex]?.[col] ?? '',
    };
  };

  for (let r = headerRowIndex + 1; r < Math.max(rawRows.length, fmtRows.length); r++) {
    const nameCell = getCell(r, 'ho_ten');
    const hoTen = cleanText(nameCell.raw, nameCell.fmt);

    const idCell = getCell(r, 'so_dinh_danh');
    const anyIdText = cleanText(idCell.raw, idCell.fmt);

    if (!hoTen && !anyIdText) {
      continue;
    }
    const normName = normalizeHeader(hoTen);
    if (normName === 'tong cong' || normName === 'tong' || normName === 'total') {
      continue;
    }
    if (!hoTen) {
      skippedCount++;
      warnings.push(`Dòng ${r + 1}: thiếu Họ và tên nên đã bỏ qua.`);
      continue;
    }

    const genderCell = getCell(r, 'gioi_tinh');
    const parsedGender = parseGender(cleanText(genderCell.raw, genderCell.fmt), 'Nam');
    const gioiTinh: 'Nam' | 'Nữ' = parsedGender === 'Nữ' ? 'Nữ' : 'Nam';

    const dobCell = getCell(r, 'ngay_sinh');
    const ngaySinhRawText = cleanText(dobCell.raw, dobCell.fmt);
    const ngaySinh = parseExcelDate(dobCell.raw, dobCell.fmt);
    if (ngaySinhRawText && !ngaySinh) {
      warnings.push(
        `Dòng ${r + 1} (${hoTen}): Ngày sinh "${ngaySinhRawText}" không đúng định dạng dd/mm/yyyy.`
      );
    }

    const danTocCell = getCell(r, 'dan_toc');
    const danToc = cleanText(danTocCell.raw, danTocCell.fmt) || 'Kinh';

    const quocTichCell = getCell(r, 'quoc_tich');
    const quocTich = cleanText(quocTichCell.raw, quocTichCell.fmt) || 'Việt Nam';

    const cleanedId = cleanIdNumber(idCell.raw, idCell.fmt, false);
    if (cleanedId.paddedZero) paddedIdCount++;

    const issueDateCell = getCell(r, 'ngay_cap_giay_to');
    const ngayCapRaw = cleanText(issueDateCell.raw, issueDateCell.fmt);
    const ngayCapGiayTo = parseExcelDate(issueDateCell.raw, issueDateCell.fmt);
    if (ngayCapRaw && !ngayCapGiayTo) {
      warnings.push(
        `Dòng ${r + 1} (${hoTen}): Ngày cấp "${ngayCapRaw}" không đúng định dạng dd/mm/yyyy.`
      );
    }

    const issuePlaceCell = getCell(r, 'noi_cap_giay_to');
    const noiCapGiayTo = cleanText(issuePlaceCell.raw, issuePlaceCell.fmt);

    const addrCell = getCell(r, 'dia_chi_lien_lac');
    const diaChiLienLac = cleanText(addrCell.raw, addrCell.fmt);

    const directCell = getCell(r, 'ty_le_so_huu_truc_tiep');
    const indirectCell = getCell(r, 'ty_le_so_huu_gian_tiep');
    const tyLeTrucTiep = clampPercent(parsePercentage(directCell.raw, directCell.fmt));
    const tyLeGianTiep = clampPercent(parsePercentage(indirectCell.raw, indirectCell.fmt));

    const criteriaCell = getCell(r, 'quyen_chi_phoi');
    const quyenChiPhoi =
      cleanText(criteriaCell.raw, criteriaCell.fmt) ||
      buildDefaultControlCriteria(tyLeTrucTiep, tyLeGianTiep);

    const nhomQhCell = getCell(r, 'nhom_quan_he');
    const nhomQuanHe = cleanText(nhomQhCell.raw, nhomQhCell.fmt);

    const kiemSoatCell = getCell(r, 'kiem_soat_doanh_nghiep');
    const kiemSoatDn = cleanText(kiemSoatCell.raw, kiemSoatCell.fmt);

    const quanLyCell = getCell(r, 'nguoi_quan_ly_dn');
    const nguoiQuanLyDn = cleanText(quanLyCell.raw, quanLyCell.fmt);

    items.push({
      id: uid('csh'),
      ho_ten: hoTen,
      ngay_sinh: ngaySinh,
      gioi_tinh: gioiTinh,
      quoc_tich: quocTich,
      dan_toc: danToc,
      so_dinh_danh: cleanedId.value,
      ngay_cap_giay_to: ngayCapGiayTo || undefined,
      noi_cap_giay_to: noiCapGiayTo || undefined,
      dia_chi_lien_lac: diaChiLienLac,
      ty_le_so_huu_truc_tiep: tyLeTrucTiep,
      ty_le_so_huu_gian_tiep: tyLeGianTiep,
      quyen_chi_phoi: quyenChiPhoi,
      nhom_quan_he: nhomQuanHe || undefined,
      kiem_soat_doanh_nghiep: kiemSoatDn || undefined,
      nguoi_quan_ly_dn: nguoiQuanLyDn || undefined,
    });
  }

  if (items.length === 0) {
    throw new Error(
      'Không tìm thấy dòng dữ liệu chủ sở hữu hưởng lợi hợp lệ nào trong file Excel.'
    );
  }

  if (paddedIdCount > 0) {
    warnings.unshift(
      `Đã tự động khôi phục số 0 ở đầu cho ${paddedIdCount} số CCCD bị Excel chuyển sang dạng số.`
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

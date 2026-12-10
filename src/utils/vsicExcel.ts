/**
 * Tiện ích đọc & xuất danh mục mã ngành kinh tế cấp 4 bằng file Excel (.xlsx, .xls, .csv)
 * Chạy 100% cục bộ trên trình duyệt bằng SheetJS (xlsx), không tải file lên máy chủ ngoài.
 *
 * Hỗ trợ tự động nhận diện cả 2 định dạng phổ biến:
 * 1. File Excel đơn giản 2–3 cột: [Mã ngành | Tên ngành | Chi tiết (tùy chọn)]
 * 2. File Phụ lục I Quyết định 36/2025/QĐ-TTg (nhiều cột: Cấp 1 | Cấp 2 | Cấp 3 | Cấp 4 | Cấp 5 | Tên ngành)
 */

import * as XLSX from 'xlsx';
import type { VsicCatalogItem } from '../data/catalogs';

export interface VsicParseResult {
  items: VsicCatalogItem[];
  sourceName: string;
  sheetName: string;
}

function normalizeHeader(cell: unknown): string {
  return String(cell ?? '')
    .trim()
    .toLowerCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/đ/g, 'd');
}

function cleanCell(cell: unknown): string {
  return String(cell ?? '').replace(/\s+/g, ' ').trim();
}

function extractFourDigitCode(cell: unknown): string | null {
  const raw = cleanCell(cell).replace(/\s+/g, '');
  if (/^\d{4}$/.test(raw)) return raw;
  return null;
}

/**
 * Đọc file Excel/CSV và trích xuất toàn bộ danh mục mã ngành cấp 4
 */
export async function parseVsicExcelFile(file: File): Promise<VsicParseResult> {
  const buffer = await file.arrayBuffer();
  const workbook = XLSX.read(buffer, { type: 'array' });

  if (!workbook.SheetNames.length) {
    throw new Error('File Excel không có trang tính (sheet) nào.');
  }

  let bestItems: VsicCatalogItem[] = [];
  let bestSheetName = workbook.SheetNames[0];

  for (const sheetName of workbook.SheetNames) {
    const sheet = workbook.Sheets[sheetName];
    if (!sheet) continue;
    const rows = XLSX.utils.sheet_to_json<unknown[]>(sheet, {
      header: 1,
      defval: '',
      raw: false,
    });
    if (rows.length === 0) continue;

    // 1. Dò dòng tiêu đề trong 15 dòng đầu tiên
    let headerRowIdx = -1;
    let colCap4 = -1;
    let colCap5 = -1;
    let colCode = -1;
    let colName = -1;
    let colDetail = -1;

    const scanLimit = Math.min(rows.length, 15);
    for (let r = 0; r < scanLimit; r++) {
      const row = rows[r];
      if (!Array.isArray(row)) continue;

      let foundCap4 = -1;
      let foundCap5 = -1;
      let foundCode = -1;
      let foundName = -1;
      let foundDetail = -1;

      row.forEach((cell, cIdx) => {
        const h = normalizeHeader(cell);
        if (!h) return;
        if (h === 'cap 4' || h.includes('cap 4') || h === 'ma cap 4') {
          foundCap4 = cIdx;
        } else if (h === 'cap 5' || h.includes('cap 5')) {
          foundCap5 = cIdx;
        } else if (
          h === 'ma' ||
          h === 'ma nganh' ||
          h.includes('ma nganh') ||
          h === 'ma_nganh' ||
          h === 'code'
        ) {
          foundCode = cIdx;
        } else if (
          h.includes('ten nganh') ||
          h === 'ten_nganh' ||
          h === 'nganh nghe' ||
          h === 'ten' ||
          h.includes('ten nganh kinh te')
        ) {
          foundName = cIdx;
        } else if (
          h.includes('chi tiet') ||
          h.includes('ghi chu') ||
          h.includes('mo ta') ||
          h === 'chi_tiet'
        ) {
          foundDetail = cIdx;
        }
      });

      if ((foundCap4 !== -1 || foundCode !== -1) && foundName !== -1) {
        headerRowIdx = r;
        colCap4 = foundCap4;
        colCap5 = foundCap5;
        colCode = foundCode;
        colName = foundName;
        colDetail = foundDetail;
        break;
      }
    }

    const extracted = new Map<string, VsicCatalogItem>();
    const startRow = headerRowIdx >= 0 ? headerRowIdx + 1 : 0;

    for (let r = startRow; r < rows.length; r++) {
      const row = rows[r];
      if (!Array.isArray(row) || row.length === 0) continue;

      let code: string | null = null;
      let name = '';
      let detail = '';

      if (headerRowIdx >= 0) {
        const codeColIdx = colCap4 !== -1 ? colCap4 : colCode;
        // Trong Phụ lục I QĐ 36/2025, 375/495 dòng cấp 4 có cả mã Cấp 4 và Cấp 5 trên cùng 1 hàng (VD: 0111 | 01110),
        // còn các dòng con cấp 5 riêng lẻ sẽ để trống cột Cấp 4. Vì vậy chỉ cần lấy các hàng có mã 4 số ở cột Cấp 4
        // (và extracted.has(code) bên dưới sẽ giữ bản ghi đầu tiên nếu người dùng lặp lại mã cấp 4 ở dòng con cấp 5).
        if (colCap4 === -1 && colCap5 !== -1 && cleanCell(row[colCap5]) !== '') {
          continue;
        }
        code = extractFourDigitCode(row[codeColIdx]);
        name = cleanCell(row[colName]);
        if (colDetail !== -1) {
          detail = cleanCell(row[colDetail]);
        }
      } else {
        // Chế độ tự dò thông minh khi file không có dòng tiêu đề chuẩn
        let codeColFound = -1;
        for (let c = 0; c < row.length; c++) {
          const maybe = extractFourDigitCode(row[c]);
          if (maybe) {
            code = maybe;
            codeColFound = c;
            break;
          }
        }
        if (code && codeColFound !== -1) {
          // Chọn ô văn bản đầu tiên có chữ (không phải toàn số) nằm sau cột mã ngành
          const textCols: string[] = [];
          for (let c = codeColFound + 1; c < row.length; c++) {
            const val = cleanCell(row[c]);
            if (val && !/^\d+$/.test(val)) {
              textCols.push(val);
            }
          }
          name = textCols[0] || '';
          detail = textCols[1] || '';
        }
      }

      if (code && name && !extracted.has(code)) {
        extracted.set(code, {
          ma_nganh: code,
          ten_nganh: name,
          goi_y_chi_tiet: detail || undefined,
        });
      }
    }

    const list = Array.from(extracted.values()).sort((a, b) =>
      a.ma_nganh.localeCompare(b.ma_nganh)
    );
    if (list.length > bestItems.length) {
      bestItems = list;
      bestSheetName = sheetName;
    }
  }

  if (bestItems.length === 0) {
    throw new Error(
      'Không tìm thấy dòng mã ngành cấp 4 nào (mã gồm 4 chữ số kèm tên ngành). Vui lòng kiểm tra lại cột "Mã ngành" / "Cấp 4" và "Tên ngành" trong file Excel.'
    );
  }

  return {
    items: bestItems,
    sourceName: file.name,
    sheetName: bestSheetName,
  };
}

/**
 * Tải xuống file Excel mẫu chuẩn QĐ 36/2025/QĐ-TTg để người dùng chỉnh sửa hoặc bổ sung toàn văn phụ lục
 */
export function downloadVsicExcelTemplate(currentItems: VsicCatalogItem[]): void {
  const rows = [
    ['Mã ngành', 'Tên ngành', 'Chi tiết gợi ý (tùy chọn)'],
    ...currentItems.map((item) => [
      item.ma_nganh,
      item.ten_nganh,
      item.goi_y_chi_tiet || '',
    ]),
  ];
  const sheet = XLSX.utils.aoa_to_sheet(rows);
  sheet['!cols'] = [{ wch: 14 }, { wch: 68 }, { wch: 52 }];
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, sheet, 'MaNganh_QD36_2025');
  XLSX.writeFile(wb, 'DanhMuc_MaNganh_QD36_2025.xlsx');
}

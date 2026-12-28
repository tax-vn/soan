/**
 * Động cơ xử lý file Word (.docx) hoàn toàn cục bộ trên trình duyệt:
 * 1. Khắc phục lỗi Microsoft Word tự tách {{truong}} thành nhiều XML <w:r><w:t> run do định dạng / kiểm tra chính tả.
 * 2. Chuẩn hóa đồng thời cú pháp {{truong}}, {{truong|filter}}, {#vong_lap}...{/vong_lap}, {#dieu_kien}...{/dieu_kien}.
 * 3. Tự động quét và nhận diện các trường cần nhập liệu từ bất kỳ file .docx nào người dùng tải lên.
 * 4. Giữ nguyên 100% định dạng gốc của Word (Quốc hiệu, tiêu ngữ, bảng, gộp ô, chú thích, phần ký tên).
 * 5. Chuyển trực tiếp XML sau khi điền dữ liệu thành bản xem trước A4 rõ ràng & đóng gói .zip toàn bộ hồ sơ.
 */

import Docxtemplater from 'docxtemplater';
import JSZip from 'jszip';
import PizZip from 'pizzip';
import { STANDARD_FIELD_KEYS } from '../data/catalogs';
import type { BieuMauWord, HoSoKhachHang } from '../types/dossier';
import {
  addDaysIso,
  docSoLuongBangChu,
  docSoTienBangChu,
  formatVietnameseDateLong,
  formatVietnameseDateShort,
  formatVietnameseNumber,
  formatVietnamesePercent,
  ghepDiaChiTruSo,
  sanitizeFilePrefix,
  TEN_LOAI_HINH,
  toVietnameseUpper,
} from './vietnamese';

const WORD_XML_TARGETS = /^word\/(document|header\d+|footer\d+|footnotes|endnotes)\.xml$/;

/**
 * Bước tiền xử lý OOXML:
 * - Gỡ bỏ thẻ kiểm tra chính tả/ngữ pháp (<w:proofErr/>, <w:noProof/>) hay cắt vụn {{truong}}
 * - Trong mỗi đoạn <w:p>, nếu các ký tự của thẻ {{...}} hoặc {#...} / {/...} bị Word xé sang nhiều <w:r><w:t>,
 *   gom toàn bộ chuỗi thẻ về <w:t> đầu tiên của thẻ (giữ nguyên định dạng <w:rPr> của ký tự đầu)
 * - Đồng thời chuyển {{...}} sang {...} để docxtemplater xử lý thống nhất với {#vong_lap} và {/vong_lap}
 */
export function normalizeWordXmlRuns(xml: string): string {
  // 1. Loại bỏ các thẻ proofErr mà Word chèn xen giữa từ tiếng Việt / dấu ngoặc nhọn
  const cleaned = xml.replace(/<w:proofErr\b[^>]*\/>/g, '');

  // 2. Xử lý từng đoạn văn <w:p ...>...</w:p> (kể cả bên trong bảng)
  return cleaned.replace(/<w:p\b[^>]*>[\s\S]*?<\/w:p>/g, (paragraphXml) => {
    if (!paragraphXml.includes('{')) return paragraphXml;

    // Thu thập tất cả các thẻ <w:t ...>...</w:t> trong đoạn văn này
    const tRegex = /(<w:t(?:\s+[^>]*)?>)([\s\S]*?)(<\/w:t>)/g;
    interface TNode {
      start: number;
      end: number;
      openTag: string;
      text: string;
      closeTag: string;
    }

    const nodes: TNode[] = [];
    let match: RegExpExecArray | null;
    while ((match = tRegex.exec(paragraphXml)) !== null) {
      nodes.push({
        start: match.index,
        end: match.index + match[0].length,
        openTag: match[1],
        text: match[2],
        closeTag: match[3],
      });
    }

    if (nodes.length === 0) return paragraphXml;

    // Ghép toàn bộ text trong đoạn và lập bản đồ vị trí ký tự -> node nào
    let fullText = '';
    const charToNode: number[] = [];
    nodes.forEach((node, idx) => {
      for (let i = 0; i < node.text.length; i++) {
        charToNode.push(idx);
      }
      fullText += node.text;
    });

    if (!fullText.includes('{')) return paragraphXml;

    // Tìm tất cả các thẻ mẫu hợp lệ:
    // - {{ten_truong}} hoặc {{ten_truong|filter}}
    // - {{#vong_lap}}, {{/vong_lap}}, {#vong_lap}, {/vong_lap}, {^dieu_kien}
    // - {ten_truong} hoặc {ten_truong|filter}
    const tagRegex = /\{\{[^{}]+\}\}|\{[#/^\s]*[a-zA-Z0-9_.\-|]+\}/g;
    const ranges: Array<{ start: number; end: number; normalized: string }> = [];
    let tm: RegExpExecArray | null;

    while ((tm = tagRegex.exec(fullText)) !== null) {
      const raw = tm[0];
      // Chuẩn hóa {{...}} -> {...} để chạy thống nhất trong docxtemplater với single delimiters { }
      let normalized = raw;
      if (raw.startsWith('{{') && raw.endsWith('}}')) {
        normalized = `{${raw.slice(2, -2).trim()}}`;
      } else {
        normalized = `{${raw.slice(1, -1).trim()}}`;
      }
      ranges.push({
        start: tm.index,
        end: tm.index + raw.length,
        normalized,
      });
    }

    if (ranges.length === 0) return paragraphXml;

    // Xây dựng lại text cho từng node: giữ nguyên ký tự ngoài thẻ, gom toàn bộ thẻ vào node bắt đầu của thẻ
    const newTexts: string[] = nodes.map(() => '');
    let cursor = 0;
    let rangeIdx = 0;

    while (cursor < fullText.length) {
      if (rangeIdx < ranges.length && cursor === ranges[rangeIdx].start) {
        const range = ranges[rangeIdx];
        const firstNodeIdx = charToNode[range.start];
        newTexts[firstNodeIdx] += range.normalized;
        cursor = range.end;
        rangeIdx++;
      } else {
        const nodeIdx = charToNode[cursor];
        newTexts[nodeIdx] += fullText[cursor];
        cursor++;
      }
    }

    // Thay lại vào paragraphXml từ cuối lên đầu để không lệch index
    let result = paragraphXml;
    for (let i = nodes.length - 1; i >= 0; i--) {
      const n = nodes[i];
      const updatedText = newTexts[i];
      // Đảm bảo xml:space="preserve" nếu có khoảng trắng đầu/cuối
      let openTag = n.openTag;
      if (
        (updatedText.startsWith(' ') || updatedText.endsWith(' ')) &&
        !openTag.includes('xml:space=')
      ) {
        openTag = '<w:t xml:space="preserve">';
      }
      result = result.slice(0, n.start) + openTag + updatedText + n.closeTag + result.slice(n.end);
    }

    return result;
  });
}

/**
 * Quét file .docx để tự động nhận diện tất cả các {{truong}}, {#vong_lap}, {#dieu_kien}
 */
export function inspectDocxTemplate(arrayBuffer: ArrayBuffer): {
  truong_phat_hien: string[];
  vong_lap_phat_hien: string[];
  truong_tuy_bien: string[];
} {
  const zip = new PizZip(arrayBuffer);
  const fields = new Set<string>();
  const loops = new Set<string>();

  Object.keys(zip.files).forEach((filename) => {
    if (!WORD_XML_TARGETS.test(filename)) return;
    const file = zip.file(filename);
    if (!file) return;
    const normalized = normalizeWordXmlRuns(file.asText());
    // Trích text từ XML sau khi đã gom run
    const plain = normalized.replace(/<[^>]+>/g, '');
    const regex = /\{([#/^\s]*)([a-zA-Z0-9_.-]+)(?:\|[a-zA-Z0-9_]+)?\}/g;
    let m: RegExpExecArray | null;
    while ((m = regex.exec(plain)) !== null) {
      const prefix = m[1].trim();
      const key = m[2].trim();
      if (!key) continue;
      if (prefix === '#' || prefix === '^') {
        loops.add(key);
      } else if (prefix === '/') {
        // Closing tag
      } else {
        fields.add(key);
      }
    }
  });

  const truong_phat_hien = Array.from(fields);
  const vong_lap_phat_hien = Array.from(loops);
  const truong_tuy_bien = truong_phat_hien.filter((k) => !STANDARD_FIELD_KEYS.has(k));

  return { truong_phat_hien, vong_lap_phat_hien, truong_tuy_bien };
}

/**
 * Bộ lọc (pipe filter) tùy biến cho docxtemplater:
 * Hỗ trợ {{von_dieu_le|number}}, {{ngay_ky|date}}, {{ngay_ky|date_short}},
 * {{ho_ten|upper}}, {{von_dieu_le|money_words}}, {{ty_le_gop_von|percent}}
 */
function applyPipeFilter(value: unknown, filterName: string): unknown {
  const filter = filterName.trim().toLowerCase();
  if (filter === 'date') {
    return formatVietnameseDateLong(value ? String(value) : '');
  }
  if (value === undefined || value === null) return '';

  switch (filter) {
    case 'number':
    case 'currency':
      return formatVietnameseNumber(value as number | string);
    case 'money_words':
    case 'chu':
      return docSoTienBangChu(value as number | string);
    case 'date_short':
      return formatVietnameseDateShort(String(value));
    case 'upper':
    case 'hoa':
      return toVietnameseUpper(String(value));
    case 'lower':
      return String(value).toLocaleLowerCase('vi-VN');
    case 'percent':
      return formatVietnamesePercent(Number(value));
    default:
      return value;
  }
}

/**
 * Custom parser an toàn cho docxtemplater (không dùng eval), hỗ trợ dot-path và pipe filters
 */
function vietnameseTemplateParser(tag: string) {
  const cleanTag = tag.trim();
  const segments = cleanTag.split('|').map((s) => s.trim()).filter(Boolean);
  const expr = segments[0] || '';
  const filters = segments.slice(1);

  return {
    get(scope: Record<string, unknown>, context: { scopeList?: Record<string, unknown>[] }) {
      if (expr === '.') return scope;
      const pathParts = expr.split('.');

      // Tìm trong scope hiện tại; nếu không có, tìm ngược lên scope cha (khi đang ở trong vòng lặp)
      let rawVal: unknown = undefined;
      const scopesToCheck: Record<string, unknown>[] = [scope];
      if (context?.scopeList && context.scopeList.length > 0) {
        for (let i = context.scopeList.length - 1; i >= 0; i--) {
          if (context.scopeList[i] !== scope) {
            scopesToCheck.push(context.scopeList[i]);
          }
        }
      }

      for (const candidateScope of scopesToCheck) {
        let cur: unknown = candidateScope;
        let found = true;
        for (const p of pathParts) {
          if (cur && typeof cur === 'object' && p in (cur as Record<string, unknown>)) {
            cur = (cur as Record<string, unknown>)[p];
          } else {
            found = false;
            break;
          }
        }
        if (found && cur !== undefined) {
          rawVal = cur;
          break;
        }
      }

      let result = rawVal;
      for (const f of filters) {
        result = applyPipeFilter(result, f);
      }
      return result;
    },
  };
}

/**
 * Xây dựng dữ liệu ngữ cảnh thống nhất từ HoSoKhachHang để điền đồng bộ vào mọi file Word mẫu
 */
export function buildTemplateContext(hoso: HoSoKhachHang): Record<string, unknown> {
  const dn = hoso.doanh_nghiep;
  const von = hoso.von;
  const nddChinh = hoso.nguoi_dai_dien[0];
  const chuSoHuu = hoso.thanh_vien[0];
  const nganhChinh = hoso.nganh_nghe.find((n) => n.la_nganh_chinh) || hoso.nganh_nghe[0];
  const diaChiTruSo = ghepDiaChiTruSo(dn.so_nha_duong, dn.xa_phuong, dn.tinh_thanh_pho);

  const stl = hoso.sau_thanh_lap;
  const namKy =
    (dn.ngay_ky || '').match(/^(\d{4})/)?.[1] || String(new Date().getFullYear());
  const ngayCapGcnIso = stl?.ngay_cap_gcn_dkdn || dn.ngay_ky || '';
  const hanGopVonIso = stl?.han_gop_von_ngay || addDaysIso(ngayCapGcnIso, 90);
  const hanGopVonShort = formatVietnameseDateShort(hanGopVonIso) || '..../..../20....';
  const ngayKyShort = formatVietnameseDateShort(dn.ngay_ky) || '..../..../20....';
  const isCoPhan = dn.loai_hinh === 'CO_PHAN';

  const thanhVienFormatted = hoso.thanh_vien.map((tv, index) => {
    const stt2 = String(index + 1).padStart(2, '0');
    const vonThucGop =
      tv.so_von_thuc_gop !== undefined && Number.isFinite(tv.so_von_thuc_gop)
        ? tv.so_von_thuc_gop
        : tv.so_von_gop;
    const cpThucTt =
      tv.so_co_phan_thuc_tt !== undefined && Number.isFinite(tv.so_co_phan_thuc_tt)
        ? tv.so_co_phan_thuc_tt
        : tv.so_co_phan;
    const tyLeThucGop =
      von.von_dieu_le > 0 ? (vonThucGop / von.von_dieu_le) * 100 : tv.ty_le_gop_von;
    const tyLeHoanThanh =
      tv.so_von_gop > 0 ? Math.min(100, (vonThucGop / tv.so_von_gop) * 100) : 100;
    const tyLeHoanThanhCp =
      tv.so_co_phan > 0 ? Math.min(100, (cpThucTt / tv.so_co_phan) * 100) : 100;
    const gcnDefault = isCoPhan ? `${stt2}/${namKy}/CP` : `${stt2}/${namKy}/GCN-PVG`;
    const soGcn = (tv.so_gcn_von_gop || '').trim() || gcnDefault;

    const ngayCapFmt = formatVietnameseDateShort(tv.ngay_cap_giay_to);
    const ngayNoiCapNhieuDong = [ngayCapFmt, tv.noi_cap_giay_to?.trim()]
      .filter(Boolean)
      .join('\n');
    const giayToNhieuDong = [
      tv.so_dinh_danh?.trim(),
      ngayCapFmt,
      tv.noi_cap_giay_to?.trim(),
    ]
      .filter(Boolean)
      .join('\n');

    const vonAmountVnd = Number(tv.so_von_gop) || 0;
    const vonTrieuRaw = vonAmountVnd / 1_000_000;
    const vonTrieuRounded = Math.round(vonTrieuRaw * 1000) / 1000;
    const soVonGopTrieu = vonTrieuRounded.toLocaleString('vi-VN', {
      minimumFractionDigits: 0,
      maximumFractionDigits: 3,
    });

    const assetLower = (tv.loai_tai_san_gop || '').trim().toLowerCase();
    const isNgoaiTe =
      assetLower.includes('ngoại tệ') ||
      assetLower.includes('ngoai te') ||
      assetLower.includes('usd') ||
      assetLower.includes('eur') ||
      assetLower.includes('jpy');
    const isVang = !isNgoaiTe && (assetLower.includes('vàng') || assetLower.includes('vang'));
    const isTienVn =
      !isNgoaiTe &&
      !isVang &&
      (!assetLower ||
        assetLower.includes('tiền') ||
        assetLower.includes('tien') ||
        assetLower.includes('vnđ') ||
        assetLower.includes('vnd') ||
        assetLower.includes('đồng việt nam') ||
        assetLower.includes('dong viet nam'));
    const isTaiSanKhac = !isNgoaiTe && !isVang && !isTienVn;

    const tyLePctFormatted = formatVietnamesePercent(tv.ty_le_gop_von);
    const tyLeSo = tyLePctFormatted.replace(/%$/, '');

    const rawDeadline = (tv.thoi_han_gop || '').trim();
    const thoiHanGopNgan = /^\d{4}-\d{2}-\d{2}$/.test(rawDeadline)
      ? formatVietnameseDateShort(rawDeadline)
      : rawDeadline || hanGopVonShort;

    const menhGiaCp = Number(von.menh_gia_co_phan) > 0 ? Number(von.menh_gia_co_phan) : 10_000;
    const soCoPhanComputed =
      Number(tv.so_co_phan) > 0
        ? Number(tv.so_co_phan)
        : vonAmountVnd > 0
        ? Math.round(vonAmountVnd / menhGiaCp)
        : 0;
    const loaiCpLower = (tv.loai_co_phan || '').trim().toLowerCase();
    const isCpUuDai = loaiCpLower.includes('ưu đãi') || loaiCpLower.includes('uu dai');
    const soCpPhoThong = isCpUuDai ? 0 : soCoPhanComputed;
    const soCpUuDai = isCpUuDai ? soCoPhanComputed : 0;
    const giaTriCpPhoThongTrieu = isCpUuDai ? '0' : soVonGopTrieu;
    const giaTriCpUuDaiTrieu = isCpUuDai ? soVonGopTrieu : '0';
    const vonTaiSanKhacVndTong = isTienVn ? 0 : vonAmountVnd;
    const vonTaiSanKhacTrieuTong =
      vonTaiSanKhacVndTong > 0
        ? (Math.round((vonTaiSanKhacVndTong / 1_000_000) * 1000) / 1000).toLocaleString('vi-VN', {
            minimumFractionDigits: 0,
            maximumFractionDigits: 3,
          })
        : '0';

    return {
      stt: index + 1,
      stt_2so: stt2,
      khong_phai_cuoi: index < hoso.thanh_vien.length - 1,
      loai_chu_the: tv.loai_chu_the,
      loai_chu_the_ten: tv.loai_chu_the === 'CA_NHAN' ? 'Cá nhân' : 'Tổ chức',
      ho_ten: tv.ho_ten,
      ho_ten_hoa: toVietnameseUpper(tv.ho_ten),
      ngay_sinh: tv.loai_chu_the === 'CA_NHAN' ? formatVietnameseDateShort(tv.ngay_sinh) : '',
      gioi_tinh: tv.loai_chu_the === 'CA_NHAN' ? tv.gioi_tinh : '',
      dan_toc: tv.dan_toc || 'Kinh',
      quoc_tich: tv.quoc_tich || 'Việt Nam',
      so_dinh_danh: tv.so_dinh_danh,
      ngay_cap_giay_to: ngayCapFmt,
      noi_cap_giay_to: tv.noi_cap_giay_to,
      ngay_noi_cap_nhieu_dong: ngayNoiCapNhieuDong,
      giay_to_phap_ly_day_du: [
        tv.so_dinh_danh,
        ngayCapFmt ? `cấp ngày ${ngayCapFmt}` : '',
        tv.noi_cap_giay_to || '',
      ]
        .filter(Boolean)
        .join(', '),
      giay_to_phap_ly_nhieu_dong: giayToNhieuDong || tv.so_dinh_danh,
      dia_chi_thuong_tru: tv.dia_chi_thuong_tru,
      dia_chi_lien_lac: tv.dia_chi_lien_lac || tv.dia_chi_thuong_tru,
      nguoi_dai_dien_uy_quyen: tv.nguoi_dai_dien_uy_quyen || '',
      so_dinh_danh_ndd_uq: tv.so_dinh_danh_ndd_uq || '',
      chuc_vu_ndd_uq: tv.chuc_vu_ndd_uq || '',
      so_von_gop: tv.so_von_gop,
      so_von_gop_trieu: soVonGopTrieu,
      von_tien_vn_trieu: isTienVn && vonAmountVnd > 0 ? soVonGopTrieu : '',
      von_tien_vn_trieu_hoac_0: isTienVn && vonAmountVnd > 0 ? soVonGopTrieu : '0',
      von_ngoai_te_trieu: isNgoaiTe && vonAmountVnd > 0 ? soVonGopTrieu : '',
      von_vang_trieu: isVang && vonAmountVnd > 0 ? soVonGopTrieu : '',
      von_tai_san_khac_trieu: isTaiSanKhac && vonAmountVnd > 0 ? soVonGopTrieu : '',
      von_tai_san_khac_hoac_0: vonTaiSanKhacTrieuTong,
      _von_tien_vn_vnd: isTienVn ? vonAmountVnd : 0,
      _von_ngoai_te_vnd: isNgoaiTe ? vonAmountVnd : 0,
      _von_vang_vnd: isVang ? vonAmountVnd : 0,
      _von_tai_san_khac_vnd: isTaiSanKhac ? vonAmountVnd : 0,
      _von_khac_ngoai_tien_vn_vnd: vonTaiSanKhacVndTong,
      _von_cp_pho_thong_vnd: isCpUuDai ? 0 : vonAmountVnd,
      _von_cp_uu_dai_vnd: isCpUuDai ? vonAmountVnd : 0,
      so_von_gop_chu: docSoTienBangChu(tv.so_von_gop),
      so_co_phan: soCoPhanComputed,
      so_co_phan_chu: docSoLuongBangChu(soCoPhanComputed, 'cổ phần'),
      so_co_phan_pho_thong: soCpPhoThong,
      gia_tri_cp_pho_thong_trieu: giaTriCpPhoThongTrieu,
      so_co_phan_uu_dai: soCpUuDai,
      gia_tri_cp_uu_dai_trieu: giaTriCpUuDaiTrieu,
      loai_co_phan: tv.loai_co_phan || 'Cổ phần phổ thông',
      ty_le_gop_von: tyLePctFormatted,
      ty_le_gop_von_so: tyLeSo,
      loai_tai_san_gop: tv.loai_tai_san_gop || 'Tiền Việt Nam',
      thoi_han_gop: tv.thoi_han_gop || hanGopVonShort,
      thoi_han_gop_ngan: thoiHanGopNgan,
      ghi_chu: tv.ghi_chu || '',
      // Trường góp vốn / thanh toán thực tế
      so_von_thuc_gop: vonThucGop,
      ty_le_thuc_gop: formatVietnamesePercent(tyLeThucGop),
      ty_le_hoan_thanh_gop: formatVietnamesePercent(tyLeHoanThanh),
      trang_thai_gop_von:
        tyLeHoanThanh >= 99.99
          ? 'đã góp đủ (100%)'
          : `đã góp được ${formatVietnamesePercent(tyLeHoanThanh)}`,
      so_co_phan_thuc_tt: cpThucTt,
      trang_thai_tt_cp:
        tyLeHoanThanhCp >= 99.99
          ? 'đã thanh toán đủ (100%)'
          : `đã thanh toán được ${formatVietnamesePercent(tyLeHoanThanhCp)}`,
      hinh_thuc_gop: tv.hinh_thuc_gop || 'Chuyển khoản',
      chung_tu_gop_von: tv.chung_tu_gop_von || '—',
      ngay_hoan_thanh_gop: formatVietnameseDateShort(tv.ngay_hoan_thanh_gop) || ngayKyShort,
      so_bb_gv_tv: `${stt2}/${namKy}/BB-GV`,
      so_bb_ttcp_cd: `${stt2}/${namKy}/BB-TTCP`,
      so_gcn_von_gop: soGcn,
      so_co_phieu: soGcn,
      ngay_dang_ky_so: formatVietnameseDateShort(tv.ngay_hoan_thanh_gop) || ngayKyShort,
    };
  });

  const thanhVienCaNhan = thanhVienFormatted
    .filter((tv) => tv.loai_chu_the !== 'TO_CHUC')
    .map((tv, idx) => ({ ...tv, stt: idx + 1 }));

  const thanhVienToChuc = thanhVienFormatted
    .filter((tv) => tv.loai_chu_the === 'TO_CHUC')
    .map((tv, idx) => ({
      ...tv,
      stt: idx + 1,
      ngay_sinh_ndd_uq: '',
      gioi_tinh_ndd_uq: '',
      quoc_tich_ndd_uq: 'Việt Nam',
      dan_toc_ndd_uq: 'Kinh',
      dia_chi_ndd_uq: tv.dia_chi_lien_lac,
    }));

  const thanhVienHopDanh = thanhVienCaNhan;
  const thanhVienGopVon = [] as typeof thanhVienCaNhan;

  const nganhNgheFormatted = hoso.nganh_nghe.map((n, index) => {
    const cleanDetail = (n.chi_tiet || '').trim().replace(/^[-–—]\s*/, '');
    const chiTietDieuLe = cleanDetail
      ? /^chi\s*tiết\s*:/i.test(cleanDetail)
        ? cleanDetail
        : `Chi tiết: ${cleanDetail}`
      : '';
    return {
      stt: index + 1,
      ma_nganh: n.ma_nganh,
      ten_nganh: n.ten_nganh,
      chi_tiet: cleanDetail ? `- ${cleanDetail}` : '',
      chi_tiet_tho: n.chi_tiet || '',
      co_chi_tiet: cleanDetail.length > 0,
      chi_tiet_dieu_le: chiTietDieuLe,
      la_nganh_chinh: n.la_nganh_chinh,
      dau_nganh_chinh: n.la_nganh_chinh ? 'X' : '',
    };
  });

  const splitAddressParts = (rawAddr: string) => {
    const parts = (rawAddr || '')
      .split(',')
      .map((p) => p.trim())
      .filter(Boolean);
    if (parts.length === 0) {
      return {
        so_nha_duong_lien_lac: '',
        xa_phuong_lien_lac: '',
        tinh_thanh_lien_lac: '',
        quoc_gia_lien_lac: 'Việt Nam',
      };
    }
    let quocGia = 'Việt Nam';
    const working = [...parts];
    const lastLower = working[working.length - 1].toLowerCase();
    if (lastLower === 'việt nam' || lastLower === 'viet nam' || lastLower === 'vietnam') {
      quocGia = working.pop() || 'Việt Nam';
    }
    if (working.length === 1) {
      return {
        so_nha_duong_lien_lac: working[0],
        xa_phuong_lien_lac: '',
        tinh_thanh_lien_lac: '',
        quoc_gia_lien_lac: quocGia,
      };
    }
    if (working.length === 2) {
      return {
        so_nha_duong_lien_lac: working[0],
        xa_phuong_lien_lac: '',
        tinh_thanh_lien_lac: working[1],
        quoc_gia_lien_lac: quocGia,
      };
    }
    const tinhThanh = working.pop() || '';
    const xaPhuong = working.pop() || '';
    return {
      so_nha_duong_lien_lac: working.join(', '),
      xa_phuong_lien_lac: xaPhuong,
      tinh_thanh_lien_lac: tinhThanh,
      quoc_gia_lien_lac: quocGia,
    };
  };

  const nguoiDaiDienFormatted = hoso.nguoi_dai_dien.map((ndd, index) => {
    const matchedMember = hoso.thanh_vien.find(
      (tv) =>
        (ndd.so_dinh_danh &&
          tv.so_dinh_danh &&
          tv.so_dinh_danh.trim() === ndd.so_dinh_danh.trim()) ||
        (ndd.ho_ten &&
          tv.ho_ten &&
          toVietnameseUpper(tv.ho_ten).trim() === toVietnameseUpper(ndd.ho_ten).trim())
    );
    const diaChiLienLac = ndd.dia_chi_lien_lac || ndd.dia_chi_thuong_tru || '';
    const addrParts = splitAddressParts(diaChiLienLac);
    const diaChiThuongTru = ndd.dia_chi_thuong_tru || diaChiLienLac;
    const ttParts = splitAddressParts(diaChiThuongTru);
    return {
      stt: index + 1,
      ho_ten: ndd.ho_ten,
      ho_ten_hoa: toVietnameseUpper(ndd.ho_ten),
      chuc_danh: ndd.chuc_danh,
      gioi_tinh: ndd.gioi_tinh,
      ngay_sinh: formatVietnameseDateShort(ndd.ngay_sinh),
      dan_toc: ndd.dan_toc || 'Kinh',
      quoc_tich: ndd.quoc_tich || 'Việt Nam',
      so_dinh_danh: ndd.so_dinh_danh,
      ngay_cap_giay_to: formatVietnameseDateShort(matchedMember?.ngay_cap_giay_to),
      noi_cap_giay_to: matchedMember?.noi_cap_giay_to || '',
      dia_chi_thuong_tru: ndd.dia_chi_thuong_tru,
      dia_chi_lien_lac: diaChiLienLac,
      ...addrParts,
      so_nha_duong_thuong_tru: ttParts.so_nha_duong_lien_lac,
      xa_phuong_thuong_tru: ttParts.xa_phuong_lien_lac,
      tinh_thanh_thuong_tru: ttParts.tinh_thanh_lien_lac,
      quoc_gia_thuong_tru: ttParts.quoc_gia_lien_lac,
      dien_thoai: ndd.dien_thoai,
      email: ndd.email,
    };
  });

  const ngayCapNhatCsh = formatVietnameseDateShort(stl?.ngay_cap_nhat_csh) || ngayKyShort;

  const fmtPctNonZero = (val: number) => (val > 0 ? formatVietnamesePercent(val) : '');

  const cshHuongLoiFormatted = hoso.chu_so_huu_huong_loi.map((c, index) => {
    const tt = Number(c.ty_le_so_huu_truc_tiep) || 0;
    const gt = Number(c.ty_le_so_huu_gian_tiep) || 0;
    const tong = tt + gt;

    // Tự động đối chiếu Ngày cấp / Cơ quan cấp từ danh sách thành viên nếu CSH chưa nhập riêng
    const matchedMember = hoso.thanh_vien.find(
      (tv) =>
        (c.so_dinh_danh && tv.so_dinh_danh && tv.so_dinh_danh.trim() === c.so_dinh_danh.trim()) ||
        (c.ho_ten &&
          tv.ho_ten &&
          toVietnameseUpper(tv.ho_ten).trim() === toVietnameseUpper(c.ho_ten).trim())
    );
    const ngayCapRaw = c.ngay_cap_giay_to || matchedMember?.ngay_cap_giay_to || '';
    const ngayCapFmt = ngayCapRaw ? formatVietnameseDateShort(ngayCapRaw) : '';
    const noiCap = (c.noi_cap_giay_to || matchedMember?.noi_cap_giay_to || '').trim();

    const legalDocParts = [c.so_dinh_danh?.trim(), ngayCapFmt, noiCap].filter(Boolean);
    const giayToNhieuDong = legalDocParts.join('\n');
    const giayToDayDu = legalDocParts.join(' - ');

    return {
      stt: index + 1,
      ho_ten: c.ho_ten,
      ho_ten_hoa: toVietnameseUpper(c.ho_ten),
      ngay_sinh: formatVietnameseDateShort(c.ngay_sinh),
      gioi_tinh: c.gioi_tinh,
      quoc_tich: c.quoc_tich || 'Việt Nam',
      dan_toc: c.dan_toc || 'Kinh',
      so_dinh_danh: c.so_dinh_danh,
      ngay_cap_giay_to: ngayCapFmt,
      noi_cap_giay_to: noiCap,
      giay_to_phap_ly_day_du: giayToDayDu || c.so_dinh_danh,
      giay_to_phap_ly_nhieu_dong: giayToNhieuDong || c.so_dinh_danh,
      dia_chi_lien_lac: c.dia_chi_lien_lac,
      ty_le_so_huu_truc_tiep: formatVietnamesePercent(tt),
      ty_le_so_huu_gian_tiep: formatVietnamesePercent(gt),
      ty_le_so_huu_tong: formatVietnamesePercent(tong),
      ty_le_vdl_tt: !isCoPhan ? fmtPctNonZero(tt) : '',
      ty_le_vdl_gt: !isCoPhan ? fmtPctNonZero(gt) : '',
      ty_le_vdl_tong: !isCoPhan ? fmtPctNonZero(tong) : '',
      ty_le_cpbq_tt: isCoPhan ? fmtPctNonZero(tt) : '',
      ty_le_cpbq_gt: isCoPhan ? fmtPctNonZero(gt) : '',
      ty_le_cpbq_tong: isCoPhan ? fmtPctNonZero(tong) : '',
      danh_dau_tvhd: dn.loai_hinh === 'HOP_DANH' ? 'X' : '',
      nhom_quan_he: c.nhom_quan_he || '',
      kiem_soat_dn: c.kiem_soat_doanh_nghiep?.trim() || '',
      quyen_chi_phoi: c.quyen_chi_phoi,
      nguoi_quan_ly_dn: c.nguoi_quan_ly_dn || '',
      ngay_cap_nhat_csh: ngayCapNhatCsh,
      ghi_chu: '',
    };
  });

  // Tính danh sách thành viên HĐQT (cho CTCP; mặc định lấy từ danh sách cổ đông nếu chưa nhập riêng)
  const rawHdqtList =
    stl?.danh_sach_hdqt && stl.danh_sach_hdqt.filter((s) => s.trim()).length > 0
      ? stl.danh_sach_hdqt.filter((s) => s.trim())
      : hoso.thanh_vien.slice(0, 3).map((t) => t.ho_ten).filter(Boolean);
  const hdqtFormatted = rawHdqtList.map((name, idx) => ({
    stt: idx + 1,
    ho_ten: name,
    ho_ten_hoa: toVietnameseUpper(name),
  }));
  const danhSachHdqtText =
    hdqtFormatted.length > 0
      ? hdqtFormatted.map((m) => `${m.stt}. Ông/Bà ${m.ho_ten}`).join('; ')
      : '1. Ông/Bà ....................; 2. Ông/Bà ....................; 3. Ông/Bà ....................';

  const chuToaHop = stl?.chu_toa_hop || hoso.thanh_vien[0]?.ho_ten || nddChinh?.ho_ten || '';
  const thuKyHop =
    stl?.thu_ky_hop || hoso.thanh_vien[1]?.ho_ten || hoso.thue_ke_toan.ho_ten_ke_toan_truong || '';
  const chuTichHoiDong = stl?.chu_tich_hoi_dong || chuToaHop;
  const chuToaHdqt = stl?.chu_toa_hdqt || chuTichHoiDong;
  const thuKyHdqt = stl?.thu_ky_hdqt || thuKyHop;
  const nguoiLapSo =
    stl?.nguoi_lap_so || hoso.thue_ke_toan.ho_ten_ke_toan_truong || thuKyHop || nddChinh?.ho_ten || '';

  const tongSoCoPhanDaBan = thanhVienFormatted.reduce(
    (sum, tv) => sum + (Number(tv.so_co_phan_thuc_tt) || 0),
    0
  );
  const tongVonDaGop = thanhVienFormatted.reduce(
    (sum, tv) => sum + (Number(tv.so_von_thuc_gop) || 0),
    0
  );
  const nhiemKyNam = stl?.nhiem_ky_nam || '05';
  const nhiemKyTu = stl?.nhiem_ky_tu_nam || namKy;
  const nhiemKyDen = stl?.nhiem_ky_den_nam || String(Number(namKy) + (Number(nhiemKyNam) || 5));

  const vonTong = Number(von.von_dieu_le) || 0;
  const nguonVonNs = Number(von.nguon_von_ngan_sach) || 0;
  const nguonVonTn = Number(von.nguon_von_tu_nhan) || 0;
  const nguonVonNn = Number(von.nguon_von_nuoc_ngoai) || 0;
  const nguonVonKhac = Math.max(0, vonTong - nguonVonNs - nguonVonTn - nguonVonNn);
  const tyLeNguonVon = (val: number) =>
    vonTong > 0 ? formatVietnamesePercent((val / vonTong) * 100) : '0';
  const cb = (cond: boolean) => (cond ? '☑' : '☐');
  const csh1tv = thanhVienFormatted[0];
  const csh1tvLaToChuc = csh1tv?.loai_chu_the === 'TO_CHUC';

  const thue = hoso.thue_ke_toan;
  const htNorm = String(thue.hinh_thuc_hach_toan || '').toLowerCase();
  const gtgtNorm = String(thue.phuong_phap_tinh_thue_gtgt || '').toLowerCase();
  const bhxhNorm = String(thue.phuong_thuc_dong_bhxh || '').toLowerCase();

  const formatTrieu = (vnd: number, allowEmpty = false): string => {
    if (allowEmpty && (!Number.isFinite(vnd) || vnd <= 0)) return '';
    const rounded = Math.round(((Number(vnd) || 0) / 1_000_000) * 1000) / 1000;
    return rounded.toLocaleString('vi-VN', {
      minimumFractionDigits: 0,
      maximumFractionDigits: 3,
    });
  };
  const tongVonTienVnVnd = thanhVienFormatted.reduce((s, tv) => s + (tv._von_tien_vn_vnd || 0), 0);
  const tongVonNgoaiTeVnd = thanhVienFormatted.reduce((s, tv) => s + (tv._von_ngoai_te_vnd || 0), 0);
  const tongVonVangVnd = thanhVienFormatted.reduce((s, tv) => s + (tv._von_vang_vnd || 0), 0);
  const tongVonTaiSanKhacVnd = thanhVienFormatted.reduce(
    (s, tv) => s + (tv._von_tai_san_khac_vnd || 0),
    0
  );
  const soLuongNdd = Math.max(1, nguoiDaiDienFormatted.length);
  const soLuongNddChu = docSoLuongBangChu(soLuongNdd).toLocaleLowerCase('vi-VN');
  const danhSachChucDanhNdd =
    Array.from(
      new Set(nguoiDaiDienFormatted.map((n) => n.chuc_danh.trim()).filter(Boolean))
    ).join(', ') || 'Giám đốc';
  const diaChiTruSoDayDu = diaChiTruSo
    ? /việt\s*nam$/i.test(diaChiTruSo.trim())
      ? diaChiTruSo.trim()
      : `${diaChiTruSo.trim()}, Việt Nam`
    : '';
  const nddChinhFormatted = nguoiDaiDienFormatted[0];
  const soBanDieuLe = String(2 + Math.max(2, hoso.thanh_vien.length)).padStart(2, '0');

  const tongVonKhacNgoaiTienVnVnd = thanhVienFormatted.reduce(
    (s, tv) => s + (tv._von_khac_ngoai_tien_vn_vnd || 0),
    0
  );
  const tongCpPhoThong = thanhVienFormatted.reduce((s, tv) => s + (tv.so_co_phan_pho_thong || 0), 0);
  const tongCpUuDai = thanhVienFormatted.reduce((s, tv) => s + (tv.so_co_phan_uu_dai || 0), 0);
  const tongGiaTriCpPhoThongVnd = thanhVienFormatted.reduce(
    (s, tv) => s + (tv._von_cp_pho_thong_vnd || 0),
    0
  );
  const tongGiaTriCpUuDaiVnd = thanhVienFormatted.reduce(
    (s, tv) => s + (tv._von_cp_uu_dai_vnd || 0),
    0
  );
  const menhGiaCpEff = Number(von.menh_gia_co_phan) > 0 ? Number(von.menh_gia_co_phan) : 10_000;
  const tongSoCpEff =
    Number(von.tong_so_co_phan) > 0
      ? Number(von.tong_so_co_phan)
      : vonTong > 0
      ? Math.round(vonTong / menhGiaCpEff)
      : tongCpPhoThong + tongCpUuDai;
  const tongSoCpDangKy =
    tongCpPhoThong + tongCpUuDai > 0 ? tongCpPhoThong + tongCpUuDai : tongSoCpEff;
  const coPhanDuKienBan = Math.max(0, tongSoCpEff - tongSoCpDangKy);
  const docSoCoPhanChu = (n: number) =>
    n <= 0 ? 'Không cổ phần' : docSoLuongBangChu(n, 'cổ phần');

  // === Dữ liệu chuẩn Mẫu số 1 — Đăng ký Doanh nghiệp tư nhân (TT 68/2025/TT-BTC) ===
  const dntnChuLlRaw = csh1tv?.dia_chi_lien_lac || nddChinhFormatted?.dia_chi_lien_lac || '';
  const dntnChuTtRaw =
    csh1tv?.dia_chi_thuong_tru || nddChinhFormatted?.dia_chi_thuong_tru || dntnChuLlRaw;
  const dntnChuLlParts = splitAddressParts(dntnChuLlRaw);
  const dntnChuTtParts = splitAddressParts(dntnChuTtRaw);
  const dntnChuDienThoai = nddChinh?.dien_thoai || dn.dien_thoai || '';
  const dntnChuEmail = nddChinh?.email || dn.email || '';

  // Phân loại 6 nhóm tài sản góp vốn (Mục 5 - Mẫu số 1)
  let dtTienVn = 0;
  let dtNgoaiTe = 0;
  let dtVang = 0;
  let dtQuyenSdDat = 0;
  let dtShtt = 0;
  let dtTaiSanKhac = 0;
  if (hoso.thanh_vien.length > 0) {
    for (const tv of hoso.thanh_vien) {
      const amt = Number(tv.so_von_gop) || 0;
      if (amt <= 0) continue;
      const a = (tv.loai_tai_san_gop || '').trim().toLowerCase();
      if (a.includes('ngoại tệ') || a.includes('ngoai te') || a.includes('usd') || a.includes('eur')) {
        dtNgoaiTe += amt;
      } else if (a.includes('vàng') || a.includes('vang')) {
        dtVang += amt;
      } else if (a.includes('đất') || a.includes('dat')) {
        dtQuyenSdDat += amt;
      } else if (a.includes('trí tuệ') || a.includes('tri tue') || a.includes('sở hữu trí tuệ')) {
        dtShtt += amt;
      } else if (
        !a ||
        a.includes('tiền') ||
        a.includes('tien') ||
        a.includes('vnđ') ||
        a.includes('vnd') ||
        a.includes('đồng việt nam') ||
        a.includes('dong viet nam')
      ) {
        dtTienVn += amt;
      } else {
        dtTaiSanKhac += amt;
      }
    }
  }
  const dtSum = dtTienVn + dtNgoaiTe + dtVang + dtQuyenSdDat + dtShtt + dtTaiSanKhac;
  if (dtSum <= 0 && vonTong > 0) {
    const p = (von.phuong_thuc_gop_von || '').toLowerCase();
    if (p.includes('ngoại tệ') || p.includes('ngoai te')) dtNgoaiTe = vonTong;
    else if (p.includes('vàng') || p.includes('vang')) dtVang = vonTong;
    else if (p.includes('đất') || p.includes('dat')) dtQuyenSdDat = vonTong;
    else if (p.includes('trí tuệ') || p.includes('tri tue')) dtShtt = vonTong;
    else dtTienVn = vonTong;
  }
  const fmtVndNonZero = (val: number) => (val > 0 ? formatVietnameseNumber(val) : '');
  const fmtTyLeNonZero = (val: number) =>
    val > 0 && vonTong > 0 ? formatVietnamesePercent((val / vonTong) * 100).replace(/%$/, '') : '';

  // Địa chỉ nhận thông báo thuế (6.3): chỉ kê khai nếu khác trụ sở chính
  const rawTaxAddr = (hoso.thue_ke_toan.dia_chi_nhan_thong_bao_thue || '').trim();
  const isTaxAddrDifferent =
    rawTaxAddr.length > 0 &&
    rawTaxAddr.toLowerCase() !== diaChiTruSo.trim().toLowerCase() &&
    rawTaxAddr.toLowerCase() !== diaChiTruSoDayDu.trim().toLowerCase();
  const taxAddrParts = isTaxAddrDifferent
    ? splitAddressParts(rawTaxAddr)
    : {
        so_nha_duong_lien_lac: '',
        xa_phuong_lien_lac: '',
        tinh_thanh_lien_lac: '',
      };

  // === Dữ liệu chuẩn Mẫu số 2 — Đăng ký Công ty TNHH một thành viên (TT 68/2025/TT-BTC & NĐ 296/2026/NĐ-CP) ===
  const coVonNuocNgoai =
    nguonVonNn > 0 ||
    (Boolean(csh1tv?.quoc_tich) && !/việt\s*nam|viet\s*nam/i.test(csh1tv.quoc_tich));

  const hasExplicitCapSources = nguonVonNs > 0 || nguonVonTn > 0 || nguonVonNn > 0;
  const m2VonNs = nguonVonNs;
  const m2VonTn = hasExplicitCapSources ? nguonVonTn : vonTong;
  const m2VonNn = nguonVonNn;
  const m2VonKhac = hasExplicitCapSources
    ? Math.max(0, vonTong - m2VonNs - m2VonTn - m2VonNn)
    : 0;

  // Mục 5a: Chủ sở hữu là cá nhân (tự để trống khi CSH là tổ chức)
  const m2CnLlRaw = !csh1tvLaToChuc
    ? csh1tv?.dia_chi_lien_lac || nddChinhFormatted?.dia_chi_lien_lac || ''
    : '';
  const m2CnTtRaw = !csh1tvLaToChuc
    ? csh1tv?.dia_chi_thuong_tru || nddChinhFormatted?.dia_chi_thuong_tru || m2CnLlRaw
    : '';
  const m2CnLlParts = !csh1tvLaToChuc
    ? splitAddressParts(m2CnLlRaw)
    : {
        so_nha_duong_lien_lac: '',
        xa_phuong_lien_lac: '',
        tinh_thanh_lien_lac: '',
        quoc_gia_lien_lac: '',
      };
  const m2CnTtParts = !csh1tvLaToChuc
    ? splitAddressParts(m2CnTtRaw)
    : {
        so_nha_duong_lien_lac: '',
        xa_phuong_lien_lac: '',
        tinh_thanh_lien_lac: '',
        quoc_gia_lien_lac: '',
      };

  // Mục 5b: Chủ sở hữu là tổ chức (tự để trống khi CSH là cá nhân)
  const m2TcAddrRaw = csh1tvLaToChuc
    ? csh1tv?.dia_chi_lien_lac || csh1tv?.dia_chi_thuong_tru || ''
    : '';
  const m2TcAddrParts = csh1tvLaToChuc
    ? splitAddressParts(m2TcAddrRaw)
    : {
        so_nha_duong_lien_lac: '',
        xa_phuong_lien_lac: '',
        tinh_thanh_lien_lac: '',
        quoc_gia_lien_lac: '',
      };

  const tcRepName = csh1tvLaToChuc
    ? csh1tv?.nguoi_dai_dien_uy_quyen || nddChinhFormatted?.ho_ten || ''
    : '';
  const tcRepId = csh1tvLaToChuc
    ? csh1tv?.so_dinh_danh_ndd_uq || nddChinhFormatted?.so_dinh_danh || ''
    : '';
  const tcMatchedNdd = csh1tvLaToChuc
    ? nguoiDaiDienFormatted.find(
        (n) =>
          (tcRepId && n.so_dinh_danh && n.so_dinh_danh.trim() === tcRepId.trim()) ||
          (tcRepName &&
            n.ho_ten &&
            toVietnameseUpper(n.ho_ten).trim() === toVietnameseUpper(tcRepName).trim())
      ) || nddChinhFormatted
    : undefined;

  const m2TcNddSoDinhDanh = csh1tvLaToChuc ? tcRepId : '';
  const m2TcNddNgayCap = csh1tvLaToChuc ? tcMatchedNdd?.ngay_cap_giay_to || '' : '';
  const m2TcNddNoiCap = csh1tvLaToChuc ? tcMatchedNdd?.noi_cap_giay_to || '' : '';

  const m2TcDaiDien = csh1tvLaToChuc
    ? [
        {
          stt: '1',
          ho_ten_hoa: toVietnameseUpper(tcRepName),
          ngay_sinh: tcMatchedNdd?.ngay_sinh || '',
          gioi_tinh: tcMatchedNdd?.gioi_tinh || '',
          so_dinh_danh: m2TcNddSoDinhDanh,
          ngay_cap: m2TcNddNgayCap,
          noi_cap: m2TcNddNoiCap,
          quoc_tich: tcMatchedNdd?.quoc_tich || 'Việt Nam',
          dan_toc: tcMatchedNdd?.dan_toc || 'Kinh',
          dia_chi_lien_lac: tcMatchedNdd?.dia_chi_lien_lac || csh1tv?.dia_chi_lien_lac || '',
          von_dai_dien: vonTong > 0 ? formatVietnameseNumber(vonTong) : '',
          ty_le_dai_dien: vonTong > 0 ? '100' : '',
          thoi_diem_dai_dien: ngayKyShort,
          ghi_chu: '',
        },
      ]
    : [
        {
          stt: '',
          ho_ten_hoa: '',
          ngay_sinh: '',
          gioi_tinh: '',
          so_dinh_danh: '',
          ngay_cap: '',
          noi_cap: '',
          quoc_tich: '',
          dan_toc: '',
          dia_chi_lien_lac: '',
          von_dai_dien: '',
          ty_le_dai_dien: '',
          thoi_diem_dai_dien: '',
          ghi_chu: '',
        },
      ];

  // Đảm bảo Mục 9 (Mẫu số 2) luôn có ít nhất 1 NĐDPL khi người dùng mới nhập Chủ sở hữu
  const nguoiDaiDienForDoc =
    nguoiDaiDienFormatted.length > 0
      ? nguoiDaiDienFormatted
      : csh1tv && !csh1tvLaToChuc
      ? [
          {
            stt: 1,
            ho_ten: csh1tv.ho_ten,
            ho_ten_hoa: csh1tv.ho_ten_hoa,
            chuc_danh: 'Giám đốc',
            gioi_tinh: csh1tv.gioi_tinh,
            ngay_sinh: csh1tv.ngay_sinh,
            dan_toc: csh1tv.dan_toc || 'Kinh',
            quoc_tich: csh1tv.quoc_tich || 'Việt Nam',
            so_dinh_danh: csh1tv.so_dinh_danh,
            ngay_cap_giay_to: csh1tv.ngay_cap_giay_to,
            noi_cap_giay_to: csh1tv.noi_cap_giay_to,
            dia_chi_thuong_tru: csh1tv.dia_chi_thuong_tru,
            dia_chi_lien_lac: csh1tv.dia_chi_lien_lac,
            ...m2CnLlParts,
            so_nha_duong_thuong_tru: m2CnTtParts.so_nha_duong_lien_lac,
            xa_phuong_thuong_tru: m2CnTtParts.xa_phuong_lien_lac,
            tinh_thanh_thuong_tru: m2CnTtParts.tinh_thanh_lien_lac,
            quoc_gia_thuong_tru: m2CnTtParts.quoc_gia_lien_lac,
            dien_thoai: dn.dien_thoai || '',
            email: dn.email || '',
          },
        ]
      : nguoiDaiDienFormatted;

  return {
    // Giá trị mặc định cho Mẫu 56 Hải quan, Mẫu 27 Tạm ngừng & các mẫu pháp quy TT 121/2026 + TT 68/2025
    so_cong_van_hq: '....../......',
    co_quan_hai_quan: 'Chi cục Hải quan khu vực II',
    ly_do_xac_nhan_hq: 'để giải thể',
    so_thong_bao_27: '01',
    tam_ngung_tu_ngay: 'ngày 01 tháng 01 năm 2027',
    tam_ngung_den_ngay: 'ngày 31 tháng 12 năm 2027',
    ly_do_tam_ngung: 'kinh doanh không hiệu quả',
    so_van_ban: `01/${namKy}`,
    thoi_han_hoat_dong: '50',
    ndd_quoc_gia: 'Việt Nam',
    fax: '',
    ngay_bat_dau_hoat_dong: '',
    so_gcn_dkkd: '',
    ngay_cap_gcn_dkkd: '',
    noi_cap_gcn_dkkd: '',
    so_dinh_danh_chu_tich: nddChinh?.so_dinh_danh || '',
    ly_do_cap_lai: 'Bị mất hoặc hư hỏng bản gốc',
    ly_do_dung_thu_tuc: 'Doanh nghiệp có nhu cầu điều chỉnh lại nội dung hồ sơ',
    so_giay_tiep_nhan: '................',
    ngay_giay_tiep_nhan: ngayKyShort,
    noi_dung_thu_tuc_dung: 'Đăng ký thay đổi nội dung đăng ký doanh nghiệp',
    so_nq_huy_giai_the: `02/${namKy}/NQ-DN`,
    ngay_nq_huy_giai_the: ngayKyShort,
    so_nq_giai_the: `01/${namKy}/NQ-DN`,
    ngay_nq_giai_the: ngayKyShort,
    ten_dvpt: '',
    ten_dvpt_nuoc_ngoai: '',
    ten_dvpt_viet_tat: '',
    ma_so_dvpt: '',
    dia_chi_dvpt: '',
    noi_dung_hd_vpdd: '',
    von_dieu_le_cu: formatVietnameseNumber(vonTong),
    thoi_diem_thay_doi_von: ngayKyShort,
    hinh_thuc_tang_giam_von: 'Tăng vốn điều lệ bằng góp thêm vốn',
    ngay_thay_doi_gan_nhat: ngayKyShort,
    lan_thay_doi: '01',
    ke_toan_ngay_sinh: '',
    ke_toan_gioi_tinh: '',
    van_ban_gui_kem: '',
    // Trường bổ sung từ mẫu riêng (ghi đè giá trị mặc định nếu người dùng đã nhập)
    ...Object.fromEntries(
      Object.entries(hoso.truong_bo_sung).filter(([, v]) => v !== undefined && v !== '')
    ),

    // Thông tin doanh nghiệp
    loai_hinh: dn.loai_hinh,
    loai_hinh_ten: TEN_LOAI_HINH[dn.loai_hinh],
    loai_ho_so: dn.loai_ho_so,
    ma_so_doanh_nghiep: dn.ma_so_doanh_nghiep || '',
    ten_cong_ty: dn.ten_cong_ty,
    ten_cong_ty_hoa: toVietnameseUpper(dn.ten_cong_ty),
    ten_nuoc_ngoai: dn.ten_nuoc_ngoai || '',
    ten_viet_tat: dn.ten_viet_tat || '',
    so_nha_duong: dn.so_nha_duong,
    xa_phuong: dn.xa_phuong,
    tinh_thanh_pho: dn.tinh_thanh_pho,
    dia_chi_tru_so: diaChiTruSo,
    dia_chi_tru_so_day_du: diaChiTruSoDayDu,
    dien_thoai: dn.dien_thoai,
    email: dn.email,
    website: dn.website,
    co_quan_tiep_nhan: dn.co_quan_tiep_nhan,
    ngay_ky: dn.ngay_ky,
    ngay_ky_chu: formatVietnameseDateLong(dn.ngay_ky),
    ngay_ky_ngan: formatVietnameseDateShort(dn.ngay_ky),
    noi_ky: dn.noi_ky || dn.tinh_thanh_pho.replace(/^(Thành phố|Tỉnh)\s+/i, ''),

    // Ngành nghề
    nganh_chinh_ma: nganhChinh?.ma_nganh || '',
    nganh_chinh_ten: nganhChinh?.ten_nganh || '',
    nganh_nghe: nganhNgheFormatted,

    // Vốn
    von_dieu_le: von.von_dieu_le,
    von_dieu_le_chu: docSoTienBangChu(von.von_dieu_le),
    von_dieu_le_trieu: formatTrieu(vonTong),
    tong_von_tien_vn_trieu: formatTrieu(tongVonTienVnVnd, true),
    tong_von_tien_vn_hoac_0: formatTrieu(tongVonTienVnVnd),
    tong_von_ngoai_te_trieu: formatTrieu(tongVonNgoaiTeVnd, true),
    tong_von_vang_trieu: formatTrieu(tongVonVangVnd, true),
    tong_von_tai_san_khac_trieu: formatTrieu(tongVonTaiSanKhacVnd, true),
    tong_von_tai_san_khac_hoac_0: formatTrieu(tongVonKhacNgoaiTienVnVnd),
    menh_gia_co_phan: menhGiaCpEff,
    menh_gia_co_phan_chu: docSoTienBangChu(menhGiaCpEff),
    tong_so_co_phan: tongSoCpEff,
    tong_so_co_phan_chu: docSoCoPhanChu(tongSoCpEff),
    tong_so_co_phan_dang_ky: tongSoCpDangKy,
    tong_so_co_phan_dang_ky_chu: docSoCoPhanChu(tongSoCpDangKy),
    co_phan_du_kien_ban: coPhanDuKienBan,
    co_phan_du_kien_ban_chu: docSoCoPhanChu(coPhanDuKienBan),
    tong_cp_pho_thong: tongCpPhoThong,
    tong_gia_tri_cp_pho_thong_trieu: formatTrieu(tongGiaTriCpPhoThongVnd),
    tong_cp_uu_dai: tongCpUuDai,
    tong_gia_tri_cp_uu_dai_trieu: formatTrieu(tongGiaTriCpUuDaiVnd),
    phuong_thuc_gop_von: von.phuong_thuc_gop_von,
    thoi_han_gop_von: von.thoi_han_gop_von,
    nguon_von_ngan_sach: von.nguon_von_ngan_sach,
    nguon_von_tu_nhan: von.nguon_von_tu_nhan,
    nguon_von_nuoc_ngoai: von.nguon_von_nuoc_ngoai,
    nguon_von_khac: nguonVonKhac,
    ty_le_von_ns: tyLeNguonVon(nguonVonNs),
    ty_le_von_tn: tyLeNguonVon(nguonVonTn),
    ty_le_von_nn: tyLeNguonVon(nguonVonNn),
    ty_le_von_khac: tyLeNguonVon(nguonVonKhac),
    ty_le_von_tong: vonTong > 0 ? '100' : '0',
    so_luong_ndd_2so: String(soLuongNdd).padStart(2, '0'),
    so_luong_ndd_chu: soLuongNddChu,
    danh_sach_chuc_danh_ndd: danhSachChucDanhNdd,
    so_ban_dieu_le: soBanDieuLe,
    ndd_ngay_cap_giay_to: nddChinhFormatted?.ngay_cap_giay_to || '',
    ndd_noi_cap_giay_to: nddChinhFormatted?.noi_cap_giay_to || '',
    ndd_so_nha_duong_lien_lac: nddChinhFormatted?.so_nha_duong_lien_lac || '',
    ndd_xa_phuong_lien_lac: nddChinhFormatted?.xa_phuong_lien_lac || '',
    ndd_tinh_thanh_lien_lac: nddChinhFormatted?.tinh_thanh_lien_lac || '',
    ndd_quoc_gia_lien_lac: nddChinhFormatted?.quoc_gia_lien_lac || 'Việt Nam',
    ndd_so_nha_thuong_tru: nddChinhFormatted?.so_nha_duong_thuong_tru || '',
    ndd_xa_phuong_thuong_tru: nddChinhFormatted?.xa_phuong_thuong_tru || '',
    ndd_tinh_thanh_thuong_tru: nddChinhFormatted?.tinh_thanh_thuong_tru || '',
    ndd_quoc_gia_thuong_tru: nddChinhFormatted?.quoc_gia_thuong_tru || 'Việt Nam',

    // Thành viên / Cổ đông / Chủ sở hữu
    thanh_vien: thanhVienFormatted,
    co_dong: thanhVienFormatted,
    thanh_vien_ca_nhan: thanhVienCaNhan,
    thanh_vien_to_chuc: thanhVienToChuc,
    thanh_vien_hop_danh: thanhVienHopDanh,
    thanh_vien_gop_von: thanhVienGopVon,
    co_tv_ca_nhan: thanhVienCaNhan.length > 0,
    co_tv_to_chuc: thanhVienToChuc.length > 0,
    chu_so_huu_ho_ten: chuSoHuu?.ho_ten || '',
    chu_so_huu_ho_ten_hoa: toVietnameseUpper(chuSoHuu?.ho_ten || ''),
    chu_so_huu_so_dinh_danh: chuSoHuu?.so_dinh_danh || '',
    chu_so_huu_dia_chi: chuSoHuu?.dia_chi_lien_lac || chuSoHuu?.dia_chi_thuong_tru || '',

    // Chủ sở hữu Công ty TNHH 1TV (Mẫu 2, Mẫu 15, Điều lệ TNHH 1TV)
    csh1tv_la_ca_nhan: !csh1tvLaToChuc,
    csh1tv_la_to_chuc: csh1tvLaToChuc,
    csh1tv_ho_ten: csh1tv?.ho_ten || nddChinhFormatted?.ho_ten || '',
    csh1tv_ho_ten_hoa: csh1tv?.ho_ten_hoa || nddChinhFormatted?.ho_ten_hoa || '',
    csh1tv_ngay_sinh: csh1tv?.ngay_sinh || nddChinhFormatted?.ngay_sinh || '',
    csh1tv_gioi_tinh: csh1tv?.gioi_tinh || nddChinhFormatted?.gioi_tinh || '',
    csh1tv_dan_toc: csh1tv?.dan_toc || nddChinhFormatted?.dan_toc || 'Kinh',
    csh1tv_quoc_tich: csh1tv?.quoc_tich || nddChinhFormatted?.quoc_tich || 'Việt Nam',
    csh1tv_so_dinh_danh: csh1tv?.so_dinh_danh || nddChinhFormatted?.so_dinh_danh || '',
    csh1tv_ngay_cap: csh1tv?.ngay_cap_giay_to || nddChinhFormatted?.ngay_cap_giay_to || '',
    csh1tv_noi_cap: csh1tv?.noi_cap_giay_to || nddChinhFormatted?.noi_cap_giay_to || '',
    csh1tv_dia_chi_lien_lac: csh1tv?.dia_chi_lien_lac || nddChinhFormatted?.dia_chi_lien_lac || '',
    csh1tv_dia_chi_thuong_tru:
      csh1tv?.dia_chi_thuong_tru || nddChinhFormatted?.dia_chi_thuong_tru || '',
    csh1tv_ndd_uq: csh1tv?.nguoi_dai_dien_uy_quyen || nddChinh?.ho_ten || '',
    csh1tv_so_dinh_danh_ndd_uq: csh1tv?.so_dinh_danh_ndd_uq || nddChinh?.so_dinh_danh || '',

    // Ô đánh dấu tự động theo biểu mẫu TT 121/2026 & TT 68/2025
    cb_tinh_trang_moi: cb(dn.loai_ho_so === 'THANH_LAP_MOI'),
    cb_ht_doc_lap: cb(htNorm.includes('độc lập') || htNorm.includes('doc_lap')),
    cb_ht_phu_thuoc: cb(htNorm.includes('phụ thuộc') || htNorm.includes('phu_thuoc')),
    cb_gtgt_khau_tru: cb(gtgtNorm.includes('khấu trừ') || gtgtNorm.includes('khau_tru')),
    cb_gtgt_tt_gtgt: cb((gtgtNorm.includes('trực tiếp') || gtgtNorm.includes('truc_tiep')) && gtgtNorm.includes('gtgt')),
    cb_gtgt_tt_doanh_so: cb(
      (gtgtNorm.includes('trực tiếp') || gtgtNorm.includes('truc_tiep')) &&
        (gtgtNorm.includes('doanh số') || gtgtNorm.includes('doanh_so') || gtgtNorm.includes('doanh thu'))
    ),
    cb_gtgt_khong_nop: cb(gtgtNorm.includes('không') || gtgtNorm.includes('khong')),
    cb_bhxh_thang: cb(bhxhNorm.includes('hàng tháng') || bhxhNorm.includes('hang_thang')),
    cb_bhxh_3thang: cb(bhxhNorm.includes('3 tháng') || bhxhNorm.includes('ba_thang') || bhxhNorm.includes('quy')),
    cb_bhxh_6thang: cb(bhxhNorm.includes('6 tháng') || bhxhNorm.includes('sau_thang')),
    cb_mo_hinh_hdtv: cb(csh1tvLaToChuc),
    cb_mo_hinh_ctct: cb(!csh1tvLaToChuc),
    cb_chuyen_doi_hkd: cb(false),
    cb_chuyen_doi_csbt: cb(false),
    cb_bctc_hop_nhat: cb(false),
    cb_bot_co: cb(false),
    cb_bot_khong: cb(true),
    cb_hien_thi_ngoai_te_co: cb(false),
    cb_hien_thi_ngoai_te_khong: cb(true),

    // Chủ Doanh nghiệp tư nhân & dữ liệu Mẫu số 1 (TT 68/2025/TT-BTC)
    dntn_chu_ho_ten_hoa: csh1tv?.ho_ten_hoa || nddChinhFormatted?.ho_ten_hoa || '',
    dntn_chu_ngay_sinh: csh1tv?.ngay_sinh || nddChinhFormatted?.ngay_sinh || '',
    dntn_chu_gioi_tinh: csh1tv?.gioi_tinh || nddChinhFormatted?.gioi_tinh || '',
    dntn_chu_so_dinh_danh: csh1tv?.so_dinh_danh || nddChinhFormatted?.so_dinh_danh || '',
    dntn_chu_dan_toc: csh1tv?.dan_toc || nddChinhFormatted?.dan_toc || 'Kinh',
    dntn_chu_quoc_tich: csh1tv?.quoc_tich || nddChinhFormatted?.quoc_tich || 'Việt Nam',
    dntn_chu_ngay_cap: csh1tv?.ngay_cap_giay_to || nddChinhFormatted?.ngay_cap_giay_to || '',
    dntn_chu_noi_cap: csh1tv?.noi_cap_giay_to || nddChinhFormatted?.noi_cap_giay_to || '',
    dntn_chu_so_nha_ll: dntnChuLlParts.so_nha_duong_lien_lac,
    dntn_chu_xa_phuong_ll: dntnChuLlParts.xa_phuong_lien_lac,
    dntn_chu_tinh_thanh_ll: dntnChuLlParts.tinh_thanh_lien_lac,
    dntn_chu_so_nha_tt: dntnChuTtParts.so_nha_duong_lien_lac,
    dntn_chu_xa_phuong_tt: dntnChuTtParts.xa_phuong_lien_lac,
    dntn_chu_tinh_thanh_tt: dntnChuTtParts.tinh_thanh_lien_lac,
    dntn_chu_dien_thoai: dntnChuDienThoai,
    dntn_chu_email: dntnChuEmail,
    von_dt_tien_vn: fmtVndNonZero(dtTienVn),
    ty_le_dt_tien_vn: fmtTyLeNonZero(dtTienVn),
    von_dt_ngoai_te: fmtVndNonZero(dtNgoaiTe),
    ty_le_dt_ngoai_te: fmtTyLeNonZero(dtNgoaiTe),
    von_dt_vang: fmtVndNonZero(dtVang),
    ty_le_dt_vang: fmtTyLeNonZero(dtVang),
    von_dt_quyen_sd_dat: fmtVndNonZero(dtQuyenSdDat),
    ty_le_dt_quyen_sd_dat: fmtTyLeNonZero(dtQuyenSdDat),
    von_dt_shtt: fmtVndNonZero(dtShtt),
    ty_le_dt_shtt: fmtTyLeNonZero(dtShtt),
    von_dt_tai_san_khac: fmtVndNonZero(dtTaiSanKhac),
    ty_le_dt_tai_san_khac: fmtTyLeNonZero(dtTaiSanKhac),
    gd_ho_ten_hoa: nddChinhFormatted?.ho_ten_hoa || '',
    gd_ngay_sinh: nddChinhFormatted?.ngay_sinh || '',
    gd_gioi_tinh: nddChinhFormatted?.gioi_tinh || '',
    gd_so_dinh_danh: nddChinhFormatted?.so_dinh_danh || '',
    gd_dien_thoai: nddChinhFormatted?.dien_thoai || '',
    thue_so_nha: taxAddrParts.so_nha_duong_lien_lac,
    thue_xa_phuong: taxAddrParts.xa_phuong_lien_lac,
    thue_tinh_thanh: taxAddrParts.tinh_thanh_lien_lac,
    thue_dien_thoai: isTaxAddrDifferent ? dn.dien_thoai || '' : '',
    thue_email: isTaxAddrDifferent ? dn.email || '' : '',

    // Dữ liệu chuẩn Mẫu số 2 — Công ty TNHH một thành viên
    co_von_nuoc_ngoai: coVonNuocNgoai,
    cb_dat_bien_gioi_co: cb(false),
    cb_dat_bien_gioi_khong: cb(coVonNuocNgoai),
    m2_cn_ho_ten_hoa: !csh1tvLaToChuc
      ? csh1tv?.ho_ten_hoa || nddChinhFormatted?.ho_ten_hoa || ''
      : '',
    m2_cn_ngay_sinh: !csh1tvLaToChuc
      ? csh1tv?.ngay_sinh || nddChinhFormatted?.ngay_sinh || ''
      : '',
    m2_cn_gioi_tinh: !csh1tvLaToChuc
      ? csh1tv?.gioi_tinh || nddChinhFormatted?.gioi_tinh || ''
      : '',
    m2_cn_so_dinh_danh: !csh1tvLaToChuc
      ? csh1tv?.so_dinh_danh || nddChinhFormatted?.so_dinh_danh || ''
      : '',
    m2_cn_so_nha_ll: m2CnLlParts.so_nha_duong_lien_lac,
    m2_cn_xa_phuong_ll: m2CnLlParts.xa_phuong_lien_lac,
    m2_cn_tinh_thanh_ll: m2CnLlParts.tinh_thanh_lien_lac,
    m2_cn_quoc_gia_ll: !csh1tvLaToChuc ? m2CnLlParts.quoc_gia_lien_lac || 'Việt Nam' : '',
    m2_cn_dien_thoai: !csh1tvLaToChuc ? nddChinh?.dien_thoai || dn.dien_thoai || '' : '',
    m2_cn_email: !csh1tvLaToChuc ? nddChinh?.email || dn.email || '' : '',
    m2_cn_dan_toc: !csh1tvLaToChuc ? csh1tv?.dan_toc || nddChinhFormatted?.dan_toc || 'Kinh' : '',
    m2_cn_quoc_tich: !csh1tvLaToChuc
      ? csh1tv?.quoc_tich || nddChinhFormatted?.quoc_tich || 'Việt Nam'
      : '',
    m2_cn_ngay_cap: !csh1tvLaToChuc
      ? csh1tv?.ngay_cap_giay_to || nddChinhFormatted?.ngay_cap_giay_to || ''
      : '',
    m2_cn_noi_cap: !csh1tvLaToChuc
      ? csh1tv?.noi_cap_giay_to || nddChinhFormatted?.noi_cap_giay_to || ''
      : '',
    m2_cn_so_nha_tt: m2CnTtParts.so_nha_duong_lien_lac,
    m2_cn_xa_phuong_tt: m2CnTtParts.xa_phuong_lien_lac,
    m2_cn_tinh_thanh_tt: m2CnTtParts.tinh_thanh_lien_lac,
    m2_cn_quoc_gia_tt: !csh1tvLaToChuc ? m2CnTtParts.quoc_gia_lien_lac || 'Việt Nam' : '',
    m2_tc_ten_hoa: csh1tvLaToChuc ? csh1tv?.ho_ten_hoa || '' : '',
    m2_tc_ma_so: csh1tvLaToChuc ? csh1tv?.so_dinh_danh || '' : '',
    m2_tc_ngay_cap: csh1tvLaToChuc ? csh1tv?.ngay_cap_giay_to || '' : '',
    m2_tc_noi_cap: csh1tvLaToChuc ? csh1tv?.noi_cap_giay_to || '' : '',
    m2_tc_so_nha: m2TcAddrParts.so_nha_duong_lien_lac,
    m2_tc_xa_phuong: m2TcAddrParts.xa_phuong_lien_lac,
    m2_tc_tinh_thanh: m2TcAddrParts.tinh_thanh_lien_lac,
    m2_tc_quoc_gia: csh1tvLaToChuc ? m2TcAddrParts.quoc_gia_lien_lac || 'Việt Nam' : '',
    m2_tc_dien_thoai: csh1tvLaToChuc ? dn.dien_thoai || '' : '',
    m2_tc_email: csh1tvLaToChuc ? dn.email || '' : '',
    m2_tc_ndd_so_dinh_danh: m2TcNddSoDinhDanh,
    m2_tc_ndd_ngay_cap: m2TcNddNgayCap,
    m2_tc_ndd_noi_cap: m2TcNddNoiCap,
    m2_tc_dai_dien: m2TcDaiDien,
    m2_von_ngan_sach: fmtVndNonZero(m2VonNs),
    m2_ty_le_von_ns: fmtTyLeNonZero(m2VonNs),
    m2_von_tu_nhan: fmtVndNonZero(m2VonTn),
    m2_ty_le_von_tn: fmtTyLeNonZero(m2VonTn),
    m2_von_nuoc_ngoai: fmtVndNonZero(m2VonNn),
    m2_ty_le_von_nn: fmtTyLeNonZero(m2VonNn),
    m2_von_khac: fmtVndNonZero(m2VonKhac),
    m2_ty_le_von_khac: fmtTyLeNonZero(m2VonKhac),

    // Người đại diện theo pháp luật
    nguoi_dai_dien: nguoiDaiDienForDoc,
    ndd_ho_ten: nddChinh?.ho_ten || '',
    ndd_ho_ten_hoa: toVietnameseUpper(nddChinh?.ho_ten || ''),
    ndd_chuc_danh: nddChinh?.chuc_danh || '',
    ndd_gioi_tinh: nddChinh?.gioi_tinh || '',
    ndd_ngay_sinh: formatVietnameseDateShort(nddChinh?.ngay_sinh || ''),
    ndd_dan_toc: nddChinh?.dan_toc || 'Kinh',
    ndd_quoc_tich: nddChinh?.quoc_tich || 'Việt Nam',
    ndd_so_dinh_danh: nddChinh?.so_dinh_danh || '',
    ndd_dia_chi_thuong_tru: nddChinh?.dia_chi_thuong_tru || '',
    ndd_dia_chi_lien_lac: nddChinh?.dia_chi_lien_lac || nddChinh?.dia_chi_thuong_tru || '',
    ndd_dien_thoai: nddChinh?.dien_thoai || '',
    ndd_email: nddChinh?.email || '',

    // Chủ sở hữu hưởng lợi
    chu_so_huu_huong_loi: cshHuongLoiFormatted,

    // Thuế, BHXH, Kế toán
    hinh_thuc_hach_toan: hoso.thue_ke_toan.hinh_thuc_hach_toan,
    phuong_phap_tinh_thue_gtgt: hoso.thue_ke_toan.phuong_phap_tinh_thue_gtgt,
    nam_tai_chinh_tu: hoso.thue_ke_toan.nam_tai_chinh_tu,
    nam_tai_chinh_den: hoso.thue_ke_toan.nam_tai_chinh_den,
    tong_so_lao_dong_du_kien: hoso.thue_ke_toan.tong_so_lao_dong_du_kien,
    phuong_thuc_dong_bhxh: hoso.thue_ke_toan.phuong_thuc_dong_bhxh,
    su_dung_hoa_don_dien_tu_text: hoso.thue_ke_toan.su_dung_hoa_don_dien_tu ? 'Có' : 'Không',
    ho_ten_ke_toan_truong: hoso.thue_ke_toan.ho_ten_ke_toan_truong,
    dien_thoai_ke_toan: hoso.thue_ke_toan.dien_thoai_ke_toan,
    so_dinh_danh_ke_toan: hoso.thue_ke_toan.so_dinh_danh_ke_toan,
    dia_chi_nhan_thong_bao_thue: hoso.thue_ke_toan.dia_chi_nhan_thong_bao_thue || diaChiTruSo,

    // Người nộp / Người được ủy quyền
    la_uy_quyen: hoso.nguoi_nop.la_nguoi_duoc_uy_quyen,
    nguoi_nop_ho_ten: hoso.nguoi_nop.ho_ten || nddChinh?.ho_ten || '',
    nguoi_nop_ho_ten_hoa: toVietnameseUpper(hoso.nguoi_nop.ho_ten || nddChinh?.ho_ten || ''),
    nguoi_nop_ngay_sinh: formatVietnameseDateShort(hoso.nguoi_nop.ngay_sinh),
    nguoi_nop_gioi_tinh: hoso.nguoi_nop.gioi_tinh,
    nguoi_nop_so_dinh_danh: hoso.nguoi_nop.so_dinh_danh || nddChinh?.so_dinh_danh || '',
    nguoi_nop_ngay_cap: formatVietnameseDateShort(hoso.nguoi_nop.ngay_cap),
    nguoi_nop_noi_cap: hoso.nguoi_nop.noi_cap,
    nguoi_nop_dia_chi_lien_lac: hoso.nguoi_nop.dia_chi_lien_lac || nddChinh?.dia_chi_lien_lac || '',
    nguoi_nop_dien_thoai: hoso.nguoi_nop.dien_thoai || nddChinh?.dien_thoai || '',
    nguoi_nop_email: hoso.nguoi_nop.email || nddChinh?.email || '',
    pham_vi_uy_quyen: hoso.nguoi_nop.pham_vi_uy_quyen,
    thoi_han_uy_quyen: hoso.nguoi_nop.thoi_han_uy_quyen,

    // Bộ hồ sơ nội bộ sau thành lập (TNHH 2TV & Cổ phần)
    nam_ky: namKy,
    ngay_cap_gcn_dkdn: formatVietnameseDateShort(ngayCapGcnIso) || '..../..../20....',
    han_gop_von_ngay: hanGopVonShort,
    ngan_hang_mo_tk: stl?.ngan_hang_mo_tk || '..........................................',
    che_do_ke_toan: stl?.che_do_ke_toan || 'Thông tư 99/2025/TT-BTC',
    chuc_danh_ke_toan: stl?.chuc_danh_ke_toan || 'Người phụ trách kế toán',
    trinh_do_ke_toan: stl?.trinh_do_ke_toan || 'Cử nhân Kế toán',
    ngay_bo_nhiem_gd: formatVietnameseDateShort(stl?.ngay_bo_nhiem_gd) || ngayKyShort,
    ngay_bo_nhiem_kt: formatVietnameseDateShort(stl?.ngay_bo_nhiem_kt) || ngayKyShort,
    nguoi_lap_so: nguoiLapSo,
    nguoi_lap_so_hoa: toVietnameseUpper(nguoiLapSo),
    ngay_cap_nhat_csh: ngayCapNhatCsh,
    so_bb_hop:
      stl?.so_bb_hop || (isCoPhan ? `01/${namKy}/BB-ĐHĐCĐ` : `01/${namKy}/BB-HĐTV`),
    so_nghi_quyet:
      stl?.so_nghi_quyet || (isCoPhan ? `01/${namKy}/NQ-ĐHĐCĐ` : `01/${namKy}/NQ-HĐTV`),
    so_bb_hdqt: stl?.so_bb_hdqt || `01/${namKy}/BB-HĐQT`,
    so_nq_hdqt: stl?.so_nq_hdqt || `01/${namKy}/NQ-HĐQT`,
    so_qd_bo_nhiem_gd:
      stl?.so_qd_bo_nhiem_gd || (isCoPhan ? `01/${namKy}/QĐ-HĐQT` : `01/${namKy}/QĐ-HĐTV`),
    so_qd_bo_nhiem_kt: stl?.so_qd_bo_nhiem_kt || `02/${namKy}/QĐ-GĐ`,
    gio_bat_dau: stl?.gio_bat_dau || '08',
    phut_bat_dau: stl?.phut_bat_dau || '30',
    gio_ket_thuc: stl?.gio_ket_thuc || '10',
    phut_ket_thuc: stl?.phut_ket_thuc || '30',
    chu_toa_hop: chuToaHop,
    chu_toa_hop_hoa: toVietnameseUpper(chuToaHop),
    thu_ky_hop: thuKyHop,
    thu_ky_hop_hoa: toVietnameseUpper(thuKyHop),
    chu_tich_hoi_dong: chuTichHoiDong,
    chu_tich_hoi_dong_hoa: toVietnameseUpper(chuTichHoiDong),
    nhiem_ky_nam: nhiemKyNam,
    nhiem_ky_tu_nam: nhiemKyTu,
    nhiem_ky_den_nam: nhiemKyDen,
    ty_le_tan_thanh: stl?.ty_le_tan_thanh || '100',
    ty_le_khong_tan_thanh: stl?.ty_le_khong_tan_thanh || '0',
    ty_le_y_kien_khac: stl?.ty_le_y_kien_khac || '0',
    y_kien_khac: stl?.y_kien_khac || 'Không có',
    tong_so_thanh_vien: hoso.thanh_vien.length,
    ban_kiem_phieu: stl?.ban_kiem_phieu || thuKyHop,
    so_tv_hdqt: hdqtFormatted.length,
    danh_sach_hdqt_text: danhSachHdqtText,
    thanh_vien_hdqt: hdqtFormatted,
    co_ban_kiem_soat: Boolean(stl?.co_ban_kiem_soat),
    nhiem_ky_bks_nam: stl?.nhiem_ky_bks_nam || nhiemKyNam,
    danh_sach_bks: stl?.danh_sach_bks || 'Không thành lập Ban kiểm soát theo Khoản 1 Điều 137 Luật Doanh nghiệp',
    thu_lao_hdqt_bks: stl?.thu_lao_hdqt_bks || 'Chưa hưởng thù lao trong năm tài chính đầu tiên',
    gio_bat_dau_hdqt: stl?.gio_bat_dau_hdqt || '10',
    phut_bat_dau_hdqt: stl?.phut_bat_dau_hdqt || '45',
    gio_ket_thuc_hdqt: stl?.gio_ket_thuc_hdqt || '11',
    phut_ket_thuc_hdqt: stl?.phut_ket_thuc_hdqt || '45',
    chu_toa_hdqt: chuToaHdqt,
    chu_toa_hdqt_hoa: toVietnameseUpper(chuToaHdqt),
    thu_ky_hdqt: thuKyHdqt,
    thu_ky_hdqt_hoa: toVietnameseUpper(thuKyHdqt),
    thoi_han_bo_nhiem_gd: stl?.thoi_han_bo_nhiem_gd || '05',
    muc_luong_gd: stl?.muc_luong_gd || 'Theo quy chế lương và hợp đồng lao động của công ty',
    co_phan_uu_dai: stl?.co_phan_uu_dai || 0,
    tong_so_co_phan_da_ban: tongSoCoPhanDaBan || von.tong_so_co_phan,
    tong_von_da_gop: tongVonDaGop || von.von_dieu_le,

    // Cờ điều kiện theo loại hình doanh nghiệp (cho {#la_cong_ty_co_phan}...{/la_cong_ty_co_phan})
    la_dntn: dn.loai_hinh === 'DNTN',
    la_tnhh_1tv: dn.loai_hinh === 'TNHH_1TV',
    la_tnhh_2tv: dn.loai_hinh === 'TNHH_2TV',
    la_cong_ty_co_phan: dn.loai_hinh === 'CO_PHAN',
    la_cong_ty_hop_danh: dn.loai_hinh === 'HOP_DANH',
    la_thanh_lap_moi: dn.loai_ho_so === 'THANH_LAP_MOI',
    la_sau_thanh_lap: dn.loai_ho_so === 'SAU_THANH_LAP',
    la_thay_doi: dn.loai_ho_so === 'THAY_DOI_NOI_DUNG',
  };
}

/**
 * Điền dữ liệu vào file Word mẫu (.docx) và trả về ArrayBuffer mới (giữ nguyên 100% định dạng)
 */
export function renderDocxBuffer(templateBuffer: ArrayBuffer, hoso: HoSoKhachHang): ArrayBuffer {
  const zip = new PizZip(templateBuffer.slice(0));

  // Tiền xử lý XML để gom các run bị Word tách vụn & chuẩn hóa {{...}} -> {...}
  Object.keys(zip.files).forEach((filename) => {
    if (!WORD_XML_TARGETS.test(filename)) return;
    const file = zip.file(filename);
    if (!file) return;
    const fixedXml = normalizeWordXmlRuns(file.asText());
    zip.file(filename, fixedXml);
  });

  const doc = new Docxtemplater(zip, {
    paragraphLoop: true,
    linebreaks: true,
    delimiters: { start: '{', end: '}' },
    parser: vietnameseTemplateParser,
    nullGetter: () => '',
  });

  const context = buildTemplateContext(hoso);
  doc.render(context);

  const out = doc.getZip().generate({
    type: 'arraybuffer',
    mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  });
  return out as ArrayBuffer;
}

/**
 * Cấu trúc block để hiển thị bản xem trước A4 an toàn qua React (không dùng dangerouslySetInnerHTML)
 */
export interface PreviewRun {
  text: string;
  bold: boolean;
  italic: boolean;
  underline: boolean;
  superscript?: boolean;
}

export interface PreviewTabColumn {
  runs: PreviewRun[];
  widthPct?: number;
  align?: 'left' | 'center' | 'right';
}

export interface PreviewParagraph {
  type: 'paragraph';
  align: 'left' | 'center' | 'right' | 'justify';
  spaceAfterPt?: number;
  runs: PreviewRun[];
  tabColumns?: PreviewTabColumn[];
}

export interface PreviewTableCell {
  paragraphs: PreviewParagraph[];
  colSpan: number;
  rowSpan?: number;
}

export interface PreviewTable {
  type: 'table';
  bordered: boolean;
  colCount?: number;
  colWidthsPct?: number[];
  rows: PreviewTableCell[][];
}

export type PreviewBlock = PreviewParagraph | PreviewTable;

function getDirectChild(parent: Element, tagName: string): Element | null {
  for (const child of Array.from(parent.childNodes)) {
    if (child.nodeType === 1 && (child as Element).tagName === tagName) {
      return child as Element;
    }
  }
  return null;
}

function getDirectChildren(parent: Element, tagName: string): Element[] {
  const out: Element[] = [];
  for (const child of Array.from(parent.childNodes)) {
    if (child.nodeType === 1 && (child as Element).tagName === tagName) {
      out.push(child as Element);
    }
  }
  return out;
}

function preserveMultiSpaces(text: string): string {
  return text.replace(/ {2,}/g, (match) => '\u00A0'.repeat(match.length - 1) + ' ');
}

function parseParagraphNode(pNode: Element, containerWidthDxa = 9468): PreviewParagraph {
  const pPr = getDirectChild(pNode, 'w:pPr');
  let align: PreviewParagraph['align'] = 'left';
  let spaceAfterPt: number | undefined;
  const tabStops: Array<{ pos: number; val: string }> = [];

  if (pPr) {
    const jc = pPr.getElementsByTagName('w:jc')[0];
    const val = jc?.getAttribute('w:val');
    if (val === 'center') align = 'center';
    else if (val === 'right') align = 'right';
    else if (val === 'both' || val === 'distribute') align = 'justify';

    const spacing = pPr.getElementsByTagName('w:spacing')[0];
    const afterTwips = Number(spacing?.getAttribute('w:after') || '');
    if (Number.isFinite(afterTwips) && afterTwips > 0) {
      spaceAfterPt = afterTwips / 20;
    }

    const tabsEl = getDirectChild(pPr, 'w:tabs');
    if (tabsEl) {
      for (const tabEl of getDirectChildren(tabsEl, 'w:tab')) {
        const tabVal = tabEl.getAttribute('w:val') || 'left';
        const pos = Number(tabEl.getAttribute('w:pos') || '');
        if (tabVal !== 'clear' && Number.isFinite(pos) && pos > 0) {
          tabStops.push({ pos, val: tabVal });
        }
      }
      tabStops.sort((a, b) => a.pos - b.pos);
    }
  }

  const runs: PreviewRun[] = [];
  const tabSegments: PreviewRun[][] = [[]];
  const childNodes = Array.from(pNode.childNodes);

  for (const child of childNodes) {
    if (child.nodeType !== 1) continue;
    const el = child as Element;
    if (el.tagName === 'w:r') {
      const rPr = getDirectChild(el, 'w:rPr');
      const bold = Boolean(
        rPr &&
          rPr.getElementsByTagName('w:b').length > 0 &&
          rPr.getElementsByTagName('w:b')[0].getAttribute('w:val') !== '0'
      );
      const italic = Boolean(
        rPr &&
          rPr.getElementsByTagName('w:i').length > 0 &&
          rPr.getElementsByTagName('w:i')[0].getAttribute('w:val') !== '0'
      );
      const underline = Boolean(
        rPr &&
          rPr.getElementsByTagName('w:u').length > 0 &&
          rPr.getElementsByTagName('w:u')[0].getAttribute('w:val') !== 'none'
      );
      const superscript = Boolean(
        rPr &&
          rPr.getElementsByTagName('w:vertAlign').length > 0 &&
          rPr.getElementsByTagName('w:vertAlign')[0].getAttribute('w:val') === 'superscript'
      );

      let buf = '';
      const flushBuf = () => {
        if (!buf) return;
        const formatted = preserveMultiSpaces(buf);
        const run: PreviewRun = {
          text: formatted,
          bold,
          italic,
          underline,
          ...(superscript ? { superscript: true } : {}),
        };
        runs.push(run);
        tabSegments[tabSegments.length - 1].push(run);
        buf = '';
      };

      for (const rChild of Array.from(el.childNodes)) {
        if (rChild.nodeType !== 1) continue;
        const rc = rChild as Element;
        if (rc.tagName === 'w:t') {
          buf += rc.textContent || '';
        } else if (rc.tagName === 'w:tab') {
          flushBuf();
          runs.push({ text: '\u00A0\u00A0\u00A0\u00A0', bold, italic, underline });
          tabSegments.push([]);
        } else if (rc.tagName === 'w:br') {
          buf += '\n';
        }
      }

      flushBuf();
    }
  }

  let tabColumns: PreviewTabColumn[] | undefined;
  if (tabSegments.length >= 2) {
    const safeWidth = containerWidthDxa > 1000 ? containerWidthDxa : 9468;
    if (tabStops.length > 0) {
      tabColumns = tabSegments.map((segRuns, idx) => {
        const isLast = idx === tabSegments.length - 1;
        const startDxa =
          idx === 0
            ? 0
            : tabStops[idx - 1]?.pos ?? Math.round((idx / tabSegments.length) * safeWidth);
        const endDxa = isLast
          ? safeWidth
          : tabStops[idx]?.pos ?? Math.round(((idx + 1) / tabSegments.length) * safeWidth);
        const spanDxa =
          endDxa > startDxa ? endDxa - startDxa : Math.round(safeWidth / tabSegments.length);
        const widthPct = isLast
          ? undefined
          : Math.max(6, Math.min(90, (spanDxa / safeWidth) * 100));
        const stopVal = idx > 0 ? tabStops[idx - 1]?.val : undefined;
        const colAlign: PreviewTabColumn['align'] =
          stopVal === 'right' ? 'right' : stopVal === 'center' ? 'center' : 'left';
        return { runs: segRuns, widthPct, align: colAlign };
      });
    } else {
      const nonEmpty = tabSegments.filter((seg) => seg.length > 0);
      if (nonEmpty.length >= 2) {
        const lastText = nonEmpty[nonEmpty.length - 1]
          .map((r) => r.text)
          .join('')
          .trim();
        if (nonEmpty.length === 2 && /^[☐☑□☒✓✔xX\s]{1,6}$/.test(lastText)) {
          tabColumns = [
            { runs: nonEmpty[0], widthPct: 70, align: 'left' },
            { runs: nonEmpty[1], align: 'left' },
          ];
        } else {
          const equalPct = Math.max(10, Math.round(100 / nonEmpty.length));
          tabColumns = nonEmpty.map((segRuns, idx) => ({
            runs: segRuns,
            widthPct: idx === nonEmpty.length - 1 ? undefined : equalPct,
            align: 'left',
          }));
        }
      }
    }
  }

  return { type: 'paragraph', align, spaceAfterPt, runs, tabColumns };
}

function extractTableGridWidths(tblEl: Element): number[] {
  const tblGrid = getDirectChild(tblEl, 'w:tblGrid');
  if (!tblGrid) return [];
  const widths: number[] = [];
  for (const colEl of getDirectChildren(tblGrid, 'w:gridCol')) {
    const w = Number(colEl.getAttribute('w:w') || '');
    if (Number.isFinite(w) && w > 0) widths.push(w);
  }
  return widths;
}

/**
 * Trích xuất cấu trúc đoạn văn & bảng từ file .docx đã điền dữ liệu để xem trước trên trang A4
 */
export function extractDocxPreviewBlocks(renderedDocxBuffer: ArrayBuffer): PreviewBlock[] {
  const zip = new PizZip(renderedDocxBuffer);
  const docXmlFile = zip.file('word/document.xml');
  if (!docXmlFile) return [];

  const xmlStr = docXmlFile.asText();
  const parser = new DOMParser();
  const xmlDoc = parser.parseFromString(xmlStr, 'application/xml');
  const body = xmlDoc.getElementsByTagName('w:body')[0];
  if (!body) return [];

  // Xác định chiều rộng nội dung khả dụng của trang (dxa) từ <w:sectPr>
  let pageContentWidthDxa = 9468;
  const sectPr = getDirectChild(body, 'w:sectPr');
  if (sectPr) {
    const pgSz = getDirectChild(sectPr, 'w:pgSz');
    const pgMar = getDirectChild(sectPr, 'w:pgMar');
    const pageW = Number(pgSz?.getAttribute('w:w') || '');
    const marL = Number(pgMar?.getAttribute('w:left') || '1418');
    const marR = Number(pgMar?.getAttribute('w:right') || '1020');
    if (Number.isFinite(pageW) && pageW > marL + marR + 2000) {
      pageContentWidthDxa = pageW - marL - marR;
    }
  }

  const blocks: PreviewBlock[] = [];

  for (const child of Array.from(body.childNodes)) {
    if (child.nodeType !== 1) continue;
    const el = child as Element;

    if (el.tagName === 'w:p') {
      blocks.push(parseParagraphNode(el, pageContentWidthDxa));
    } else if (el.tagName === 'w:tbl') {
      // Kiểm tra xem bảng có kẻ viền hay là bảng không viền (như Quốc hiệu / phần ký tên / danh sách checkbox)
      const tblPr = getDirectChild(el, 'w:tblPr');
      const tblBorders = tblPr ? getDirectChild(tblPr, 'w:tblBorders') : null;
      let bordered = true;
      if (tblBorders) {
        const top = getDirectChild(tblBorders, 'w:top')?.getAttribute('w:val');
        const insideH = getDirectChild(tblBorders, 'w:insideH')?.getAttribute('w:val');
        if (top === 'none' && (!insideH || insideH === 'none')) {
          bordered = false;
        }
      }

      const gridWidths = extractTableGridWidths(el);
      const totalGridW = gridWidths.reduce((s, w) => s + w, 0);
      const colWidthsPct =
        gridWidths.length >= 2 && totalGridW > 0
          ? gridWidths.map((w) => (w / totalGridW) * 100)
          : undefined;

      const rows: PreviewTableCell[][] = [];
      const activeVMerge = new Map<number, PreviewTableCell>();
      let maxCols = 0;

      for (const trNode of Array.from(el.childNodes)) {
        if (trNode.nodeType !== 1 || (trNode as Element).tagName !== 'w:tr') continue;
        const rowCells: PreviewTableCell[] = [];
        let colCursor = 0;

        for (const tcNode of Array.from(trNode.childNodes)) {
          if (tcNode.nodeType !== 1 || (tcNode as Element).tagName !== 'w:tc') continue;
          const tcEl = tcNode as Element;
          const tcPr = getDirectChild(tcEl, 'w:tcPr');
          const gridSpanRaw = Number(
            (tcPr ? getDirectChild(tcPr, 'w:gridSpan') : null)?.getAttribute('w:val') || '1'
          );
          const colSpan = Number.isFinite(gridSpanRaw) && gridSpanRaw > 0 ? gridSpanRaw : 1;

          const vMergeEl = tcPr ? getDirectChild(tcPr, 'w:vMerge') : null;
          const vMergeVal = vMergeEl ? vMergeEl.getAttribute('w:val') || 'continue' : null;

          if (vMergeEl && vMergeVal !== 'restart') {
            const master = activeVMerge.get(colCursor);
            if (master) {
              master.rowSpan = (master.rowSpan || 1) + 1;
            }
            colCursor += colSpan;
            continue;
          }

          // Tính chiều rộng nội dung thực tế của ô (dxa) để căn đúng vị trí tab stop
          const tcWAttr = Number(
            (tcPr ? getDirectChild(tcPr, 'w:tcW') : null)?.getAttribute('w:w') || ''
          );
          const gridSpanW =
            gridWidths.length > 0
              ? gridWidths.slice(colCursor, colCursor + colSpan).reduce((s, w) => s + w, 0)
              : 0;
          const rawCellW =
            Number.isFinite(tcWAttr) && tcWAttr > 200
              ? tcWAttr
              : gridSpanW > 200
              ? gridSpanW
              : pageContentWidthDxa;
          const cellContentWidthDxa = Math.max(1200, rawCellW - 150);

          const paragraphs: PreviewParagraph[] = [];
          for (const pChild of Array.from(tcEl.childNodes)) {
            if (pChild.nodeType !== 1) continue;
            const childEl = pChild as Element;
            if (childEl.tagName === 'w:p') {
              paragraphs.push(parseParagraphNode(childEl, cellContentWidthDxa));
            } else if (childEl.tagName === 'w:tbl') {
              // Giữ nguyên căn thẳng cột cho bảng lồng bên trong ô (ví dụ danh sách chọn checkbox trong file Word tải lên)
              const nestedGrid = extractTableGridWidths(childEl);
              const nestedTotalW = nestedGrid.reduce((s, w) => s + w, 0);
              for (const nTr of getDirectChildren(childEl, 'w:tr')) {
                const nCells = getDirectChildren(nTr, 'w:tc');
                if (nCells.length === 0) continue;
                const cellWidths = nCells.map((nTc, idx) => {
                  const nTcPr = getDirectChild(nTc, 'w:tcPr');
                  const w = Number(
                    (nTcPr ? getDirectChild(nTcPr, 'w:tcW') : null)?.getAttribute('w:w') || ''
                  );
                  if (Number.isFinite(w) && w > 0) return w;
                  return nestedGrid[idx] || 0;
                });
                const rowSumW = cellWidths.reduce((s, w) => s + w, 0) || nestedTotalW;

                const tabColumns: PreviewTabColumn[] = [];
                const flatRuns: PreviewRun[] = [];
                nCells.forEach((nTc, idx) => {
                  const cellRuns: PreviewRun[] = [];
                  let cellAlign: PreviewTabColumn['align'] = 'left';
                  for (const nP of getDirectChildren(nTc, 'w:p')) {
                    const parsed = parseParagraphNode(nP, cellWidths[idx] || cellContentWidthDxa);
                    if (parsed.align === 'center' || parsed.align === 'right') {
                      cellAlign = parsed.align;
                    }
                    cellRuns.push(...parsed.runs);
                  }
                  if (idx > 0 && flatRuns.length > 0 && cellRuns.length > 0) {
                    flatRuns.push({
                      text: '\u00A0\u00A0\u00A0\u00A0',
                      bold: false,
                      italic: false,
                      underline: false,
                    });
                  }
                  flatRuns.push(...cellRuns);

                  const isLast = idx === nCells.length - 1;
                  const widthPct =
                    isLast
                      ? undefined
                      : rowSumW > 0 && cellWidths[idx] > 0
                      ? Math.max(6, Math.min(90, (cellWidths[idx] / rowSumW) * 100))
                      : Math.round(100 / nCells.length);

                  tabColumns.push({ runs: cellRuns, widthPct, align: cellAlign });
                });

                if (flatRuns.length > 0) {
                  paragraphs.push({
                    type: 'paragraph',
                    align: 'left',
                    spaceAfterPt: 2,
                    runs: flatRuns,
                    tabColumns: tabColumns.length >= 2 ? tabColumns : undefined,
                  });
                }
              }
            }
          }

          const cell: PreviewTableCell = { paragraphs, colSpan, rowSpan: 1 };
          if (vMergeVal === 'restart') {
            for (let c = colCursor; c < colCursor + colSpan; c++) {
              activeVMerge.set(c, cell);
            }
          } else {
            for (let c = colCursor; c < colCursor + colSpan; c++) {
              activeVMerge.delete(c);
            }
          }

          rowCells.push(cell);
          colCursor += colSpan;
        }
        if (colCursor > maxCols) maxCols = colCursor;
        if (rowCells.length > 0) rows.push(rowCells);
      }

      blocks.push({ type: 'table', bordered, colCount: maxCols, colWidthsPct, rows });
    }
  }

  return blocks;
}

/** Kiểm tra file .docx có định dạng trang ngang (Landscape) hay không */
export function isDocxLandscape(renderedDocxBuffer: ArrayBuffer): boolean {
  try {
    const zip = new PizZip(renderedDocxBuffer);
    const docXml = zip.file('word/document.xml')?.asText() || '';
    return /w:orient="landscape"/i.test(docXml);
  } catch {
    return false;
  }
}

/**
 * Tạo tên file xuất tự động theo chuẩn: {{ten_viet_tat}}_{{hau_to_file}}.docx
 */
export function buildOutputFileName(hoso: HoSoKhachHang, template: BieuMauWord): string {
  const prefix = sanitizeFilePrefix(
    hoso.doanh_nghiep.ten_viet_tat || hoso.doanh_nghiep.ten_cong_ty
  );
  const suffix = sanitizeFilePrefix(template.hau_to_file || template.ten_bieu_mau);
  return `${prefix}_${suffix}.docx`;
}

/**
 * Tải xuống trực tiếp một file Blob
 */
export function triggerBlobDownload(blob: Blob, filename: string): void {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 1500);
}

/**
 * Xuất một file .docx đơn lẻ
 */
export function exportSingleDocx(hoso: HoSoKhachHang, template: BieuMauWord): string {
  const buffer = renderDocxBuffer(template.file_data, hoso);
  const filename = buildOutputFileName(hoso, template);
  const blob = new Blob([buffer], {
    type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  });
  triggerBlobDownload(blob, filename);
  return filename;
}

/**
 * Xuất cả bộ hồ sơ gồm nhiều file .docx đóng gói vào một file .zip
 */
export async function exportDossierZip(
  hoso: HoSoKhachHang,
  templates: BieuMauWord[]
): Promise<{ zipName: string; fileCount: number }> {
  const zip = new JSZip();
  const usedNames = new Set<string>();

  for (const tpl of templates) {
    const buffer = renderDocxBuffer(tpl.file_data, hoso);
    let filename = buildOutputFileName(hoso, tpl);
    let counter = 2;
    while (usedNames.has(filename)) {
      filename = filename.replace(/\.docx$/i, `_${counter}.docx`);
      counter++;
    }
    usedNames.add(filename);
    zip.file(filename, buffer);
  }

  const prefix = sanitizeFilePrefix(
    hoso.doanh_nghiep.ten_viet_tat || hoso.doanh_nghiep.ten_cong_ty
  );
  const zipName = `${prefix}_BoHoSoDKDN.zip`;
  const zipBlob = await zip.generateAsync({ type: 'blob' });
  triggerBlobDownload(zipBlob, zipName);
  return { zipName, fileCount: templates.length };
}

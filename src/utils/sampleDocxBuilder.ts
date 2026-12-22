/**
 * Tạo các file Word mẫu (.docx) chuẩn OOXML ngay trên trình duyệt với định dạng hành chính Việt Nam
 * (Khổ A4, lề chuẩn Nghị định 30/2020/NĐ-CP, font Times New Roman 13pt, Quốc hiệu - Tiêu ngữ, bảng có viền, phần ký tên).
 * Người dùng có thể tải các file này về mở bằng Microsoft Word để tùy chỉnh hoặc tải lên file Word riêng của mình.
 */

import PizZip from 'pizzip';
import type { BieuMauWord } from '../types/dossier';
import { inspectDocxTemplate } from './docxEngine';
import { buildPostIncTemplates } from './postIncDocxBuilder';

function escXml(str: string): string {
  return str
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}

interface RunOpt {
  text: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  size?: number; // half-points (26 = 13pt, 24 = 12pt, 28 = 14pt)
  color?: string; // hex 6 ký tự không có # (VD: "64748B")
}

function wRun(opt: RunOpt): string {
  const sz = opt.size ?? 26;
  const rPr = [
    '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/>',
    opt.bold ? '<w:b/>' : '',
    opt.italic ? '<w:i/>' : '',
    opt.underline ? '<w:u w:val="single"/>' : '',
    opt.color ? `<w:color w:val="${opt.color}"/>` : '',
    `<w:sz w:val="${sz}"/><w:szCs w:val="${sz}"/>`,
  ].join('');
  return `<w:r><w:rPr>${rPr}</w:rPr><w:t xml:space="preserve">${escXml(opt.text)}</w:t></w:r>`;
}

function wPara(
  runs: Array<string | RunOpt>,
  opts?: {
    align?: 'left' | 'center' | 'right' | 'both';
    spaceBefore?: number;
    spaceAfter?: number;
    firstLineIndent?: number;
  }
): string {
  const align = opts?.align ?? 'left';
  const before = opts?.spaceBefore ?? 40;
  const after = opts?.spaceAfter ?? 80;
  const indent = opts?.firstLineIndent
    ? `<w:ind w:firstLine="${opts.firstLineIndent}"/>`
    : '';
  const pPr = `<w:pPr><w:spacing w:before="${before}" w:after="${after}" w:line="276" w:lineRule="auto"/>${indent}<w:jc w:val="${align}"/></w:pPr>`;
  const inner = runs
    .map((r) => (typeof r === 'string' ? wRun({ text: r }) : wRun(r)))
    .join('');
  return `<w:p>${pPr}${inner}</w:p>`;
}

function wQuocHieu(): string {
  return [
    wPara([{ text: 'CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM', bold: true, size: 26 }], {
      align: 'center',
      spaceBefore: 0,
      spaceAfter: 20,
    }),
    wPara([{ text: 'Độc lập - Tự do - Hạnh phúc', bold: true, underline: true, size: 26 }], {
      align: 'center',
      spaceBefore: 0,
      spaceAfter: 120,
    }),
  ].join('');
}

function wTable(
  rows: string[][],
  opts?: { bordered?: boolean; headerRow?: boolean; colWidths?: number[] }
): string {
  const bordered = opts?.bordered ?? true;
  const headerRow = opts?.headerRow ?? true;
  const borderXml = bordered
    ? `<w:tblBorders>
         <w:top w:val="single" w:sz="6" w:space="0" w:color="334155"/>
         <w:left w:val="single" w:sz="6" w:space="0" w:color="334155"/>
         <w:bottom w:val="single" w:sz="6" w:space="0" w:color="334155"/>
         <w:right w:val="single" w:sz="6" w:space="0" w:color="334155"/>
         <w:insideH w:val="single" w:sz="4" w:space="0" w:color="64748B"/>
         <w:insideV w:val="single" w:sz="4" w:space="0" w:color="64748B"/>
       </w:tblBorders>`
    : `<w:tblBorders>
         <w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>
         <w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>
         <w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>
         <w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>
         <w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>
         <w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>
       </w:tblBorders>`;

  const trs = rows
    .map((cells, rIdx) => {
      const isHeader = headerRow && rIdx === 0;
      const tcs = cells
        .map((cellXml, cIdx) => {
          const width = opts?.colWidths?.[cIdx];
          const tcW = width ? `<w:tcW w:w="${width}" w:type="dxa"/>` : '';
          const shd = isHeader && bordered ? '<w:shd w:val="clear" w:color="auto" w:fill="F1F5F9"/>' : '';
          return `<w:tc><w:tcPr>${tcW}${shd}</w:tcPr>${cellXml}</w:tc>`;
        })
        .join('');
      return `<w:tr>${tcs}</w:tr>`;
    })
    .join('');

  return `<w:tbl><w:tblPr><w:tblW w:w="9500" w:type="dxa"/>${borderXml}</w:tblPr>${trs}</w:tbl>`;
}

function buildMinimalDocx(bodyInnerXml: string): ArrayBuffer {
  const zip = new PizZip();

  zip.file(
    '[Content_Types].xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
</Types>`
  );

  zip.file(
    '_rels/.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`
  );

  zip.file(
    'word/_rels/document.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>`
  );

  zip.file(
    'word/styles.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults>
    <w:rPrDefault>
      <w:rPr>
        <w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/>
        <w:sz w:val="26"/>
        <w:szCs w:val="26"/>
      </w:rPr>
    </w:rPrDefault>
  </w:docDefaults>
</w:styles>`
  );

  zip.file(
    'word/document.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    ${bodyInnerXml}
    <w:sectPr>
      <w:pgSz w:w="11906" w:h="16838"/>
      <w:pgMar w:top="1134" w:right="850" w:bottom="1134" w:left="1417" w:header="708" w:footer="708" w:gutter="0"/>
    </w:sectPr>
  </w:body>
</w:document>`
  );

  return zip.generate({
    type: 'arraybuffer',
    mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  }) as ArrayBuffer;
}

/** 1. Giấy đề nghị đăng ký doanh nghiệp (dùng chung đa loại hình nhờ khối điều kiện) */
function createGiayDeNghiBuffer(): ArrayBuffer {
  const body = [
    wQuocHieu(),
    wPara([{ text: '{{noi_ky}}, {{ngay_ky|date}}', italic: true }], { align: 'right' }),
    wPara([{ text: 'GIẤY ĐỀ NGHỊ ĐĂNG KÝ DOANH NGHIỆP', bold: true, size: 28 }], {
      align: 'center',
      spaceBefore: 120,
      spaceAfter: 40,
    }),
    wPara([{ text: '({{loai_hinh_ten}})', bold: true, italic: true, size: 26 }], {
      align: 'center',
      spaceAfter: 140,
    }),
    wPara([{ text: 'Kính gửi: ', bold: true }, { text: '{{co_quan_tiep_nhan}}', bold: true }], {
      align: 'center',
      spaceAfter: 160,
    }),
    wPara([
      'Tôi là: ',
      { text: '{{ndd_ho_ten|upper}}', bold: true },
      ' — Chức danh: {{ndd_chuc_danh}}; Số định danh cá nhân: {{ndd_so_dinh_danh}}.',
    ]),
    wPara([
      'Đề nghị đăng ký thành lập doanh nghiệp với các nội dung chi tiết sau đây:',
    ]),

    wPara([{ text: '1. Tên doanh nghiệp:', bold: true }], { spaceBefore: 120 }),
    wPara(['- Tên công ty viết bằng tiếng Việt: ', { text: '{{ten_cong_ty|upper}}', bold: true }]),
    wPara(['- Tên công ty viết bằng tiếng nước ngoài: {{ten_nuoc_ngoai}}']),
    wPara(['- Tên công ty viết tắt: {{ten_viet_tat}}']),

    wPara([{ text: '2. Địa chỉ trụ sở chính:', bold: true }], { spaceBefore: 100 }),
    wPara(['Địa chỉ: {{dia_chi_tru_so}}']),
    wPara(['Điện thoại: {{dien_thoai}}    |    Email: {{email}}    |    Website: {{website}}']),

    wPara([{ text: '3. Ngành, nghề kinh doanh:', bold: true }], { spaceBefore: 100 }),
    wTable(
      [
        [
          wPara([{ text: 'STT', bold: true, size: 24 }], { align: 'center' }),
          wPara([{ text: 'Tên ngành và chi tiết ngành nghề', bold: true, size: 24 }], { align: 'center' }),
          wPara([{ text: 'Mã ngành', bold: true, size: 24 }], { align: 'center' }),
          wPara([{ text: 'Ngành chính', bold: true, size: 24 }], { align: 'center' }),
        ],
        [
          wPara([{ text: '{#nganh_nghe}{{stt}}', size: 24 }], { align: 'center' }),
          wPara([{ text: '{{ten_nganh}} {{chi_tiet}}', size: 24 }]),
          wPara([{ text: '{{ma_nganh}}', size: 24 }], { align: 'center' }),
          wPara([{ text: '{{dau_nganh_chinh}}{/nganh_nghe}', bold: true, size: 24 }], { align: 'center' }),
        ],
      ],
      { bordered: true, headerRow: true, colWidths: [800, 5600, 1500, 1600] }
    ),

    wPara([{ text: '4. Vốn điều lệ:', bold: true }], { spaceBefore: 120 }),
    wPara([
      '- Vốn điều lệ (bằng số): ',
      { text: '{{von_dieu_le|number}} VNĐ', bold: true },
    ]),
    wPara([
      '- Vốn điều lệ (bằng chữ): ',
      { text: '{{von_dieu_le_chu}}', italic: true, bold: true },
    ]),
    wPara(['- Phương thức góp vốn: {{phuong_thuc_gop_von}}. Thời hạn góp đủ vốn: {{thoi_han_gop_von}}.']),
    wPara([
      '{#la_cong_ty_co_phan}- Tổng số cổ phần: {{tong_so_co_phan|number}} cổ phần; Mệnh giá cổ phần: {{menh_gia_co_phan|number}} VNĐ/cổ phần.{/la_cong_ty_co_phan}',
    ]),
    wPara([
      '{#la_tnhh_1tv}- Thông tin Chủ sở hữu công ty: {{chu_so_huu_ho_ten|upper}} (Số định danh/MSDN: {{chu_so_huu_so_dinh_danh}}), địa chỉ: {{chu_so_huu_dia_chi}}.{/la_tnhh_1tv}',
    ]),

    wPara([{ text: '5. Người đại diện theo pháp luật:', bold: true }], { spaceBefore: 100 }),
    wTable(
      [
        [
          wPara([{ text: 'STT', bold: true, size: 24 }], { align: 'center' }),
          wPara([{ text: 'Họ và tên', bold: true, size: 24 }], { align: 'center' }),
          wPara([{ text: 'Chức danh', bold: true, size: 24 }], { align: 'center' }),
          wPara([{ text: 'Số định danh', bold: true, size: 24 }], { align: 'center' }),
          wPara([{ text: 'Địa chỉ liên lạc', bold: true, size: 24 }], { align: 'center' }),
        ],
        [
          wPara([{ text: '{#nguoi_dai_dien}{{stt}}', size: 24 }], { align: 'center' }),
          wPara([{ text: '{{ho_ten|upper}}', bold: true, size: 24 }]),
          wPara([{ text: '{{chuc_danh}}', size: 24 }]),
          wPara([{ text: '{{so_dinh_danh}}', size: 24 }], { align: 'center' }),
          wPara([{ text: '{{dia_chi_lien_lac}}{/nguoi_dai_dien}', size: 24 }]),
        ],
      ],
      { bordered: true, headerRow: true, colWidths: [700, 2200, 1600, 1800, 3200] }
    ),

    wPara([{ text: '6. Thông tin đăng ký thuế và bảo hiểm xã hội:', bold: true }], { spaceBefore: 120 }),
    wPara(['- Hình thức hạch toán: {{hinh_thuc_hach_toan}}; Phương pháp tính thuế GTGT: {{phuong_phap_tinh_thue_gtgt}}.']),
    wPara(['- Năm tài chính: từ {{nam_tai_chinh_tu}} đến {{nam_tai_chinh_den}}; Sử dụng hóa đơn điện tử: {{su_dung_hoa_don_dien_tu_text}}.']),
    wPara(['- Tổng số lao động dự kiến: {{tong_so_lao_dong_du_kien}} người; Phương thức đóng BHXH: {{phuong_thuc_dong_bhxh}}.']),
    wPara(['- Người phụ trách kế toán / Kế toán trưởng: {{ho_ten_ke_toan_truong}} (ĐT: {{dien_thoai_ke_toan}}).']),

    wPara([
      'Tôi cam kết hoàn toàn chịu trách nhiệm trước pháp luật về tính hợp pháp, chính xác và trung thực của nội dung đăng ký doanh nghiệp nêu trên.',
    ], { align: 'both', spaceBefore: 120 }),

    wTable(
      [
        [
          wPara(['']),
          [
            wPara([{ text: 'NGƯỜI ĐẠI DIỆN THEO PHÁP LUẬT', bold: true, size: 24 }], { align: 'center', spaceAfter: 20 }),
            wPara([{ text: '(Ký và ghi rõ họ tên)', italic: true, size: 22 }], { align: 'center', spaceAfter: 2880 }),
            wPara([{ text: '{{ndd_ho_ten|upper}}', bold: true, size: 26 }], { align: 'center' }),
          ].join(''),
        ],
      ],
      { bordered: false, headerRow: false, colWidths: [4500, 5000] }
    ),
  ].join('');

  return buildMinimalDocx(body);
}

/** 2. Điều lệ công ty */
function createDieuLeBuffer(): ArrayBuffer {
  const body = [
    wQuocHieu(),
    wPara([{ text: 'ĐIỀU LỆ', bold: true, size: 30 }], { align: 'center', spaceBefore: 100, spaceAfter: 40 }),
    wPara([{ text: '{{ten_cong_ty|upper}}', bold: true, size: 28 }], { align: 'center', spaceAfter: 160 }),
    wPara([
      'Căn cứ Luật Doanh nghiệp hiện hành và các văn bản hướng dẫn thi hành, hôm nay {{ngay_ky|date}}, tại {{noi_ky}}, chúng tôi thông qua Điều lệ tổ chức và hoạt động của ',
      { text: '{{ten_cong_ty|upper}}', bold: true },
      ' với các điều khoản sau:',
    ], { align: 'both' }),

    wPara([{ text: 'CHƯƠNG I. TÊN, TRỤ SỞ, NGÀNH NGHỀ KINH DOANH', bold: true }], { align: 'center', spaceBefore: 140 }),
    wPara([{ text: 'Điều 1. Tên và loại hình doanh nghiệp', bold: true }]),
    wPara(['1. Tên công ty viết bằng tiếng Việt: ', { text: '{{ten_cong_ty|upper}}', bold: true }]),
    wPara(['2. Tên công ty viết bằng tiếng nước ngoài: {{ten_nuoc_ngoai}}']),
    wPara(['3. Tên công ty viết tắt: {{ten_viet_tat}}']),
    wPara(['4. Loại hình doanh nghiệp: {{loai_hinh_ten}}.']),

    wPara([{ text: 'Điều 2. Trụ sở chính và thông tin liên hệ', bold: true }]),
    wPara(['Trụ sở chính đặt tại: {{dia_chi_tru_so}}. Điện thoại: {{dien_thoai}}. Email: {{email}}.']),

    wPara([{ text: 'Điều 3. Ngành, nghề kinh doanh', bold: true }]),
    wPara(['Ngành, nghề kinh doanh chính: {{nganh_chinh_ma}} - {{nganh_chinh_ten}}. Chi tiết danh mục ngành nghề đăng ký:']),
    wTable(
      [
        [
          wPara([{ text: 'STT', bold: true, size: 24 }], { align: 'center' }),
          wPara([{ text: 'Mã ngành', bold: true, size: 24 }], { align: 'center' }),
          wPara([{ text: 'Tên ngành nghề kinh doanh', bold: true, size: 24 }], { align: 'center' }),
        ],
        [
          wPara([{ text: '{#nganh_nghe}{{stt}}', size: 24 }], { align: 'center' }),
          wPara([{ text: '{{ma_nganh}}', size: 24 }], { align: 'center' }),
          wPara([{ text: '{{ten_nganh}} {{chi_tiet}}{/nganh_nghe}', size: 24 }]),
        ],
      ],
      { bordered: true, headerRow: true, colWidths: [900, 1600, 7000] }
    ),

    wPara([{ text: 'CHƯƠNG II. VỐN ĐIỀU LỆ VÀ PHẦN VỐN GÓP / CỔ PHẦN', bold: true }], { align: 'center', spaceBefore: 140 }),
    wPara([{ text: 'Điều 4. Vốn điều lệ và phương thức góp vốn', bold: true }]),
    wPara([
      '1. Vốn điều lệ của Công ty là: ',
      { text: '{{von_dieu_le|number}} đồng', bold: true },
      ' (Bằng chữ: ',
      { text: '{{von_dieu_le_chu}}', italic: true },
      ').',
    ]),
    wPara(['2. Phương thức góp vốn: {{phuong_thuc_gop_von}}. Thời hạn góp đủ vốn: {{thoi_han_gop_von}}.']),
    wPara([
      '{#la_cong_ty_co_phan}3. Vốn điều lệ được chia thành {{tong_so_co_phan|number}} cổ phần phổ thông với mệnh giá {{menh_gia_co_phan|number}} đồng/cổ phần.{/la_cong_ty_co_phan}',
    ]),
    wPara([
      '{#la_tnhh_1tv}3. Chủ sở hữu duy nhất của Công ty là {{chu_so_huu_ho_ten|upper}} (Số định danh/MSDN: {{chu_so_huu_so_dinh_danh}}) góp 100% vốn điều lệ.{/la_tnhh_1tv}',
    ]),
    wPara([
      '{#la_tnhh_2tv}3. Cơ cấu tổ chức quản lý gồm: Hội đồng thành viên, Chủ tịch Hội đồng thành viên và Giám đốc/Tổng giám đốc.{/la_tnhh_2tv}',
    ]),
    wPara([
      '{#la_cong_ty_co_phan}4. Cơ cấu tổ chức quản lý gồm: Đại hội đồng cổ đông, Hội đồng quản trị và Giám đốc/Tổng giám đốc.{/la_cong_ty_co_phan}',
    ]),

    wPara([{ text: 'Điều 5. Người đại diện theo pháp luật', bold: true }], { spaceBefore: 100 }),
    wPara([
      'Người đại diện theo pháp luật của Công ty là ông/bà ',
      { text: '{{ndd_ho_ten|upper}}', bold: true },
      ', chức danh: {{ndd_chuc_danh}}, số định danh cá nhân: {{ndd_so_dinh_danh}}, địa chỉ liên lạc: {{ndd_dia_chi_lien_lac}}.',
    ]),

    wPara([{ text: 'CHƯƠNG III. CHỮ KÝ THÔNG QUA ĐIỀU LỆ', bold: true }], { align: 'center', spaceBefore: 140 }),
    wTable(
      [
        [
          wPara([{ text: 'STT', bold: true, size: 24 }], { align: 'center' }),
          wPara([{ text: 'Họ và tên thành viên / cổ đông', bold: true, size: 24 }], { align: 'center' }),
          wPara([{ text: 'Phần vốn góp (VNĐ)', bold: true, size: 24 }], { align: 'center' }),
          wPara([{ text: 'Tỷ lệ', bold: true, size: 24 }], { align: 'center' }),
          wPara([{ text: 'Ký tên', bold: true, size: 24 }], { align: 'center' }),
        ],
        [
          wPara([{ text: '{#thanh_vien}{{stt}}', size: 24 }], { align: 'center' }),
          wPara([{ text: '{{ho_ten|upper}}', bold: true, size: 24 }]),
          wPara([{ text: '{{so_von_gop|number}}', size: 24 }], { align: 'right' }),
          wPara([{ text: '{{ty_le_gop_von}}', size: 24 }], { align: 'center' }),
          wPara([{ text: '{/thanh_vien}', size: 24 }], { align: 'center' }),
        ],
      ],
      { bordered: true, headerRow: true, colWidths: [700, 3200, 2100, 1200, 2300] }
    ),
  ].join('');

  return buildMinimalDocx(body);
}

/** 3. Danh sách thành viên / Cổ đông sáng lập */
function createDanhSachThanhVienBuffer(): ArrayBuffer {
  const body = [
    wQuocHieu(),
    wPara([
      {
        text: '{#la_cong_ty_co_phan}DANH SÁCH CỔ ĐÔNG SÁNG LẬP{/la_cong_ty_co_phan}{#la_tnhh_2tv}DANH SÁCH THÀNH VIÊN CÔNG TY TNHH HAI THÀNH VIÊN TRỞ LÊN{/la_tnhh_2tv}{#la_tnhh_1tv}THÔNG TIN CHỦ SỞ HỮU CÔNG TY TNHH MỘT THÀNH VIÊN{/la_tnhh_1tv}{#la_cong_ty_hop_danh}DANH SÁCH THÀNH VIÊN CÔNG TY HỢP DANH{/la_cong_ty_hop_danh}{#la_dntn}THÔNG TIN CHỦ DOANH NGHIỆP TƯ NHÂN{/la_dntn}',
        bold: true,
        size: 28,
      },
    ], { align: 'center', spaceBefore: 100 }),
    wPara([{ text: 'Tên doanh nghiệp: {{ten_cong_ty|upper}}', bold: true }], { align: 'center' }),
    wPara([{ text: 'Vốn điều lệ: {{von_dieu_le|number}} VNĐ ({{von_dieu_le_chu}})', italic: true }], { align: 'center', spaceAfter: 140 }),

    wTable(
      [
        [
          wPara([{ text: 'STT', bold: true, size: 22 }], { align: 'center' }),
          wPara([{ text: 'Họ tên / Tên tổ chức', bold: true, size: 22 }], { align: 'center' }),
          wPara([{ text: 'Ngày sinh / Giới tính', bold: true, size: 22 }], { align: 'center' }),
          wPara([{ text: 'Số định danh / MSDN', bold: true, size: 22 }], { align: 'center' }),
          wPara([{ text: 'Địa chỉ liên lạc', bold: true, size: 22 }], { align: 'center' }),
          wPara([{ text: 'Vốn góp (VNĐ)', bold: true, size: 22 }], { align: 'center' }),
          wPara([{ text: 'Tỷ lệ (%)', bold: true, size: 22 }], { align: 'center' }),
          wPara([{ text: 'Ghi chú / NĐD ủy quyền', bold: true, size: 22 }], { align: 'center' }),
        ],
        [
          wPara([{ text: '{#thanh_vien}{{stt}}', size: 22 }], { align: 'center' }),
          wPara([{ text: '{{ho_ten|upper}}', bold: true, size: 22 }]),
          wPara([{ text: '{{ngay_sinh}} {{gioi_tinh}}', size: 22 }], { align: 'center' }),
          wPara([{ text: '{{so_dinh_danh}}', size: 22 }], { align: 'center' }),
          wPara([{ text: '{{dia_chi_lien_lac}}', size: 22 }]),
          wPara([{ text: '{{so_von_gop|number}}', size: 22 }], { align: 'right' }),
          wPara([{ text: '{{ty_le_gop_von}}', size: 22 }], { align: 'center' }),
          wPara([{ text: '{{nguoi_dai_dien_uy_quyen}} {{ghi_chu}}{/thanh_vien}', size: 22 }]),
        ],
      ],
      { bordered: true, headerRow: true, colWidths: [550, 1800, 1050, 1300, 1800, 1250, 750, 1000] }
    ),

    wPara([{ text: '{{noi_ky}}, {{ngay_ky|date}}', italic: true }], { align: 'right', spaceBefore: 160 }),
    wTable(
      [
        [
          wPara(['']),
          [
            wPara([{ text: 'NGƯỜI ĐẠI DIỆN THEO PHÁP LUẬT', bold: true, size: 24 }], { align: 'center', spaceAfter: 20 }),
            wPara([{ text: '(Ký và ghi rõ họ tên)', italic: true, size: 22 }], { align: 'center', spaceAfter: 2880 }),
            wPara([{ text: '{{ndd_ho_ten|upper}}', bold: true, size: 26 }], { align: 'center' }),
          ].join(''),
        ],
      ],
      { bordered: false, headerRow: false, colWidths: [4500, 5000] }
    ),
  ].join('');

  return buildMinimalDocx(body);
}

/** 4. Danh sách Chủ sở hữu hưởng lợi */
function createChuSoHuuHuongLoiBuffer(): ArrayBuffer {
  const body = [
    wQuocHieu(),
    wPara([{ text: 'DANH SÁCH CHỦ SỞ HỮU HƯỞNG LỢI CỦA DOANH NGHIỆP', bold: true, size: 28 }], {
      align: 'center',
      spaceBefore: 100,
    }),
    wPara([{ text: 'Tên doanh nghiệp: {{ten_cong_ty|upper}}', bold: true }], { align: 'center', spaceAfter: 140 }),
    wPara([
      'Kê khai thông tin cá nhân là chủ sở hữu hưởng lợi của doanh nghiệp theo quy định của Luật Doanh nghiệp:',
    ]),

    wTable(
      [
        [
          wPara([{ text: 'STT', bold: true, size: 22 }], { align: 'center' }),
          wPara([{ text: 'Họ và tên', bold: true, size: 22 }], { align: 'center' }),
          wPara([{ text: 'Ngày sinh / GT', bold: true, size: 22 }], { align: 'center' }),
          wPara([{ text: 'Số định danh cá nhân', bold: true, size: 22 }], { align: 'center' }),
          wPara([{ text: 'Địa chỉ liên lạc', bold: true, size: 22 }], { align: 'center' }),
          wPara([{ text: 'Tỷ lệ sở hữu TT / GT', bold: true, size: 22 }], { align: 'center' }),
          wPara([{ text: 'Tiêu chí xác định quyền chi phối', bold: true, size: 22 }], { align: 'center' }),
        ],
        [
          wPara([{ text: '{#chu_so_huu_huong_loi}{{stt}}', size: 22 }], { align: 'center' }),
          wPara([{ text: '{{ho_ten|upper}}', bold: true, size: 22 }]),
          wPara([{ text: '{{ngay_sinh}} {{gioi_tinh}}', size: 22 }], { align: 'center' }),
          wPara([{ text: '{{so_dinh_danh}}', size: 22 }], { align: 'center' }),
          wPara([{ text: '{{dia_chi_lien_lac}}', size: 22 }]),
          wPara([{ text: '{{ty_le_so_huu_truc_tiep}} / {{ty_le_so_huu_gian_tiep}}', size: 22 }], { align: 'center' }),
          wPara([{ text: '{{quyen_chi_phoi}}{/chu_so_huu_huong_loi}', size: 22 }]),
        ],
      ],
      { bordered: true, headerRow: true, colWidths: [550, 1750, 1100, 1400, 1800, 1200, 1700] }
    ),

    wPara([{ text: '{{noi_ky}}, {{ngay_ky|date}}', italic: true }], { align: 'right', spaceBefore: 160 }),
    wTable(
      [
        [
          wPara(['']),
          [
            wPara([{ text: 'NGƯỜI ĐẠI DIỆN THEO PHÁP LUẬT', bold: true, size: 24 }], { align: 'center', spaceAfter: 20 }),
            wPara([{ text: '(Ký và ghi rõ họ tên)', italic: true, size: 22 }], { align: 'center', spaceAfter: 2880 }),
            wPara([{ text: '{{ndd_ho_ten|upper}}', bold: true, size: 26 }], { align: 'center' }),
          ].join(''),
        ],
      ],
      { bordered: false, headerRow: false, colWidths: [4500, 5000] }
    ),
  ].join('');

  return buildMinimalDocx(body);
}

/** 5. Giấy ủy quyền nộp hồ sơ đăng ký doanh nghiệp */
function createGiayUyQuyenBuffer(): ArrayBuffer {
  const body = [
    wQuocHieu(),
    wPara([{ text: 'GIẤY ỦY QUYỀN', bold: true, size: 28 }], { align: 'center', spaceBefore: 100 }),
    wPara([{ text: '(V/v: Nộp hồ sơ và nhận kết quả đăng ký doanh nghiệp)', italic: true }], {
      align: 'center',
      spaceAfter: 140,
    }),

    wPara([{ text: 'I. BÊN ỦY QUYỀN:', bold: true }]),
    wPara(['Họ và tên: ', { text: '{{ndd_ho_ten|upper}}', bold: true }, ' — Chức danh: {{ndd_chuc_danh}}']),
    wPara(['Số định danh cá nhân: {{ndd_so_dinh_danh}} — Ngày sinh: {{ndd_ngay_sinh}}']),
    wPara(['Địa chỉ liên lạc: {{ndd_dia_chi_lien_lac}}']),
    wPara(['Là Người đại diện theo pháp luật của: ', { text: '{{ten_cong_ty|upper}}', bold: true }]),

    wPara([{ text: 'II. BÊN ĐƯỢC ỦY QUYỀN:', bold: true }], { spaceBefore: 120 }),
    wPara(['Họ và tên: ', { text: '{{nguoi_nop_ho_ten|upper}}', bold: true }]),
    wPara(['Số định danh cá nhân: {{nguoi_nop_so_dinh_danh}} — Ngày sinh: {{nguoi_nop_ngay_sinh}}']),
    wPara(['Địa chỉ liên lạc: {{nguoi_nop_dia_chi_lien_lac}}']),
    wPara(['Điện thoại: {{nguoi_nop_dien_thoai}} — Email: {{nguoi_nop_email}}']),

    wPara([{ text: 'III. NỘI DUNG VÀ THỜI HẠN ỦY QUYỀN:', bold: true }], { spaceBefore: 120 }),
    wPara(['1. Phạm vi ủy quyền: {{pham_vi_uy_quyen}} tại {{co_quan_tiep_nhan}}.']),
    wPara(['2. Thời hạn ủy quyền: {{thoi_han_uy_quyen}}.']),
    wPara(['3. Bên được ủy quyền không được ủy quyền lại cho bên thứ ba và chịu trách nhiệm trước pháp luật về phạm vi công việc được ủy quyền.'], {
      align: 'both',
    }),

    wPara([{ text: '{{noi_ky}}, {{ngay_ky|date}}', italic: true }], { align: 'right', spaceBefore: 160 }),
    wTable(
      [
        [
          [
            wPara([{ text: 'BÊN ĐƯỢC ỦY QUYỀN', bold: true, size: 24 }], { align: 'center', spaceAfter: 20 }),
            wPara([{ text: '(Ký và ghi rõ họ tên)', italic: true, size: 22 }], { align: 'center', spaceAfter: 2880 }),
            wPara([{ text: '{{nguoi_nop_ho_ten|upper}}', bold: true, size: 24 }], { align: 'center' }),
          ].join(''),
          [
            wPara([{ text: 'BÊN ỦY QUYỀN', bold: true, size: 24 }], { align: 'center', spaceAfter: 20 }),
            wPara([{ text: '(Ký và ghi rõ họ tên)', italic: true, size: 22 }], { align: 'center', spaceAfter: 2880 }),
            wPara([{ text: '{{ndd_ho_ten|upper}}', bold: true, size: 24 }], { align: 'center' }),
          ].join(''),
        ],
      ],
      { bordered: false, headerRow: false, colWidths: [4750, 4750] }
    ),
  ].join('');

  return buildMinimalDocx(body);
}

/** 6. Mẫu số 56 Hải quan — Đề nghị xác nhận hoàn thành nghĩa vụ nộp thuế */
function createMau56HaiQuanBuffer(): ArrayBuffer {
  const body = [
    wPara([{ text: 'Mẫu số 56', bold: true, size: 22, color: '64748B' }], {
      align: 'right',
      spaceBefore: 0,
      spaceAfter: 120,
    }),

    // Tiêu đề 2 cột: Tên công ty + Số công văn (trái) / Quốc hiệu + Ngày ký (phải)
    wTable(
      [
        [
          [
            wPara([{ text: '{{ten_cong_ty|upper}}', bold: true, size: 24 }], {
              align: 'center',
              spaceBefore: 0,
              spaceAfter: 20,
            }),
            wPara([{ text: '______________', bold: true, size: 22 }], {
              align: 'center',
              spaceBefore: 0,
              spaceAfter: 60,
            }),
            wPara([{ text: 'Số: {{so_cong_van_hq}}', size: 24 }], {
              align: 'center',
              spaceBefore: 0,
              spaceAfter: 40,
            }),
            wPara(
              [{ text: 'V/v đề nghị xác nhận hoàn thành nghĩa vụ nộp thuế', size: 24 }],
              { align: 'center', spaceBefore: 0, spaceAfter: 60 }
            ),
          ].join(''),
          [
            wPara([{ text: 'CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM', bold: true, size: 24 }], {
              align: 'center',
              spaceBefore: 0,
              spaceAfter: 20,
            }),
            wPara(
              [{ text: 'Độc lập - Tự do - Hạnh phúc', bold: true, underline: true, size: 24 }],
              { align: 'center', spaceBefore: 0, spaceAfter: 80 }
            ),
            wPara([{ text: '{{noi_ky}}, {{ngay_ky|date}}', italic: true, size: 24 }], {
              align: 'center',
              spaceBefore: 0,
              spaceAfter: 60,
            }),
          ].join(''),
        ],
      ],
      { bordered: false, headerRow: false, colWidths: [4300, 5200] }
    ),

    wPara([{ text: 'Kính gửi: {{co_quan_hai_quan}}', size: 28 }], {
      align: 'center',
      spaceBefore: 220,
      spaceAfter: 200,
    }),

    wPara(
      [
        'Căn cứ Khoản 01 Điều 41 Thông tư số 86/2026/TT-BTC ngày 30/06/2026 của Bộ Trưởng Bộ Tài chính quy định về quản lý thuế đối với hàng hóa xuất khẩu, nhập khẩu.',
      ],
      { align: 'both', firstLineIndent: 567, spaceAfter: 100 }
    ),

    wPara(
      ['Tên Công ty/tên cơ quan nhà nước có thẩm quyền: ', '{{ten_cong_ty|upper}}'],
      { align: 'both', firstLineIndent: 567, spaceAfter: 100 }
    ),

    wPara(
      [
        'Địa chỉ (đối với Công ty là địa chỉ ghi trên giấy chứng nhận đăng ký doanh nghiệp): {{dia_chi_tru_so}}',
      ],
      { align: 'both', firstLineIndent: 567, spaceAfter: 100 }
    ),

    wPara(
      [
        'Địa chỉ liên hệ (kèm SĐT): {{dia_chi_nhan_thong_bao_thue}}, Điện thoại: {{dien_thoai}}',
      ],
      { align: 'both', firstLineIndent: 567, spaceAfter: 100 }
    ),

    wPara(
      [
        'Đề nghị Chi cục Hải quan khu vực/đơn vị Hải quan xác nhận hoàn thành nghĩa vụ nộp thuế cho: {{ten_cong_ty|upper}}, mã số thuế: {{ma_so_doanh_nghiep}}.',
      ],
      { align: 'both', firstLineIndent: 567, spaceAfter: 100 }
    ),

    wPara(
      ['Lý do xác nhận hoàn thành nghĩa vụ nộp thuế: {{ly_do_xac_nhan_hq}}'],
      { align: 'both', firstLineIndent: 567, spaceAfter: 40 }
    ),

    wPara(
      ['(Ghi rõ để giải thể, đóng mã số thuế, mục đích khác.........)'],
      { align: 'both', firstLineIndent: 567, spaceAfter: 220 }
    ),

    // Phần Nơi nhận (trái) & Chữ ký Người đại diện theo pháp luật (phải, cách 2 inch = 2880 twips)
    wTable(
      [
        [
          [
            wPara([{ text: 'Nơi nhận:', bold: true, italic: true, size: 22 }], {
              align: 'left',
              spaceBefore: 0,
              spaceAfter: 30,
            }),
            wPara([{ text: '- Như trên;', size: 22 }], {
              align: 'left',
              spaceBefore: 0,
              spaceAfter: 20,
            }),
            wPara([{ text: '- Lưu: VT,', size: 22 }], {
              align: 'left',
              spaceBefore: 0,
              spaceAfter: 20,
            }),
          ].join(''),
          [
            wPara([{ text: 'NGƯỜI ĐẠI DIỆN THEO PHÁP LUẬT', bold: true, size: 24 }], {
              align: 'center',
              spaceBefore: 0,
              spaceAfter: 20,
            }),
            wPara([{ text: '(hoặc NGƯỜI ĐƯỢC ỦY QUYỀN)', bold: true, size: 24 }], {
              align: 'center',
              spaceBefore: 0,
              spaceAfter: 20,
            }),
            wPara([{ text: '(Ký, ghi rõ họ tên, đóng dấu)', italic: true, size: 22 }], {
              align: 'center',
              spaceBefore: 0,
              spaceAfter: 2880,
            }),
            wPara([{ text: '{{ndd_ho_ten|upper}}', size: 26 }], {
              align: 'center',
              spaceBefore: 0,
              spaceAfter: 120,
            }),
          ].join(''),
        ],
      ],
      { bordered: false, headerRow: false, colWidths: [4100, 5400] }
    ),

    // Ghi chú cuối trang
    wPara([{ text: 'Ghi chú:', bold: true, italic: true, size: 22, color: '475569' }], {
      spaceBefore: 360,
      spaceAfter: 30,
    }),
    wPara([{ text: 'Hồ sơ Công ty gửi kèm:', size: 22, color: '475569' }], {
      spaceBefore: 0,
      spaceAfter: 30,
    }),
    wPara(
      [
        {
          text: '- Giấy chứng nhận đăng ký doanh nghiệp/Giấy chứng nhận ưu đãi đầu tư; Giấy chứng nhận đăng ký mã số thuế: bản chụp (có ký tên, đóng dấu của Công ty) hoặc bản sao nếu có;',
          size: 22,
          color: '475569',
        },
      ],
      { align: 'both', spaceBefore: 0, spaceAfter: 30 }
    ),
    wPara(
      [
        {
          text: '- Trường hợp xác nhận hoàn thành nghĩa vụ nộp thuế đối với Chi nhánh Công ty thì hồ sơ như nêu trên phải bao gồm của Công ty và Chi nhánh Công ty.',
          size: 22,
          color: '475569',
        },
      ],
      { align: 'both', spaceBefore: 0, spaceAfter: 40 }
    ),
  ].join('');

  return buildMinimalDocx(body);
}

/**
 * 7. MẪU SỐ 27 — THÔNG BÁO VỀ VIỆC TẠM NGỪNG KINH DOANH CỦA DOANH NGHIỆP
 * (Cố định SĐT 0918691322 và Email thongbao.khaithue@gmail.com theo yêu cầu; khoảng ký 2 inch = 2880 twips)
 */
function createMau27TamNgungBuffer(): ArrayBuffer {
  const body = [
    // Quốc hiệu (phải) & Tên công ty + Số thông báo (trái)
    wTable(
      [
        [
          [
            wPara([{ text: '{{ten_cong_ty|upper}}', size: 24 }], {
              align: 'center',
              spaceBefore: 0,
              spaceAfter: 20,
            }),
            wPara([{ text: '---------', size: 24 }], {
              align: 'center',
              spaceBefore: 0,
              spaceAfter: 40,
            }),
            wPara([{ text: 'Số: {{so_thong_bao_27}}', size: 24 }], {
              align: 'center',
              spaceBefore: 0,
              spaceAfter: 20,
            }),
          ].join(''),
          [
            wPara([{ text: 'CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM', bold: true, size: 24 }], {
              align: 'center',
              spaceBefore: 0,
              spaceAfter: 20,
            }),
            wPara([{ text: 'Độc lập - Tự do - Hạnh phúc', bold: true, size: 24 }], {
              align: 'center',
              spaceBefore: 0,
              spaceAfter: 20,
            }),
            wPara([{ text: '------------------', size: 24 }], {
              align: 'center',
              spaceBefore: 0,
              spaceAfter: 40,
            }),
            wPara([{ text: '{{noi_ky}}, {{ngay_ky|date}}', italic: true, size: 24 }], {
              align: 'center',
              spaceBefore: 0,
              spaceAfter: 20,
            }),
          ].join(''),
        ],
      ],
      { bordered: false, headerRow: false, colWidths: [4200, 5300] }
    ),

    // Tiêu đề Thông báo
    wPara([{ text: 'THÔNG BÁO', bold: true, size: 28 }], {
      align: 'center',
      spaceBefore: 200,
      spaceAfter: 60,
    }),
    wPara([{ text: 'Về việc tạm ngừng kinh doanh của doanh nghiệp', bold: true, size: 26 }], {
      align: 'center',
      spaceBefore: 0,
      spaceAfter: 80,
    }),
    wPara([{ text: 'Kính gửi: {{co_quan_tiep_nhan}}', size: 26 }], {
      align: 'center',
      spaceBefore: 0,
      spaceAfter: 160,
    }),

    // Nội dung doanh nghiệp
    wPara(
      [
        'Tên doanh nghiệp (',
        { text: 'ghi bằng chữ in hoa', italic: true },
        '): {{ten_cong_ty|upper}}',
      ],
      { spaceAfter: 100 }
    ),
    wPara(['Mã số doanh nghiệp/Mã số thuế: {{ma_so_doanh_nghiep}}'], { spaceAfter: 120 }),

    wPara([{ text: '1. Trường hợp tạm ngừng kinh doanh:', italic: true }], { spaceAfter: 60 }),
    wPara([{ text: 'a) Đối với doanh nghiệp:', italic: true }], { spaceAfter: 80 }),

    wPara(
      [
        'Thông báo tạm ngừng kinh doanh kể từ {{tam_ngung_tu_ngay}} đến hết {{tam_ngung_den_ngay}}',
      ],
      { align: 'both', spaceAfter: 80 }
    ),
    wPara(['Lý do tạm ngừng: {{ly_do_tam_ngung}}'], { align: 'both', spaceAfter: 80 }),
    wPara(
      [
        'Sau khi doanh nghiệp tạm ngừng kinh doanh, đề nghị Quý Cơ quan chuyển tình trạng của tất cả các chi nhánh/văn phòng đại diện/địa điểm kinh doanh của doanh nghiệp trong Cơ sở dữ liệu quốc gia về đăng ký doanh nghiệp sang tình trạng “Tạm ngừng kinh doanh, hoạt động”.',
      ],
      { align: 'both', spaceAfter: 100 }
    ),

    // Thông tin người đại diện (cố định SĐT và Email theo yêu cầu)
    wPara(['Thông tin người đại diện theo pháp luật của doanh nghiệp:'], { spaceAfter: 80 }),
    wPara(['1. Họ, chữ đệm và tên: {{ndd_ho_ten|upper}}'], { spaceAfter: 80 }),
    wPara(['Số điện thoại: 0918691322'], { spaceAfter: 80 }),
    wPara(
      [
        'Địa chỉ thư điện tử: ',
        { text: 'thongbao.khaithue@gmail.com', underline: true },
      ],
      { spaceAfter: 180 }
    ),

    // Cam kết của doanh nghiệp
    wPara(
      [
        'Doanh nghiệp cam kết hoàn toàn chịu trách nhiệm trước pháp luật về tính hợp pháp, chính xác và trung thực của nội dung Thông báo này.',
      ],
      { align: 'both', spaceAfter: 60 }
    ),
    wPara(
      [
        'Người ký tại Thông báo này cam kết là người có quyền và nghĩa vụ thực hiện thủ tục đăng ký doanh nghiệp theo quy định của pháp luật và Điều lệ công ty.',
      ],
      { align: 'both', spaceAfter: 220 }
    ),

    // Phần ký tên lệch phải (khoảng trống ký 2 inch = 2880 twips)
    wTable(
      [
        [
          wPara([''], { spaceBefore: 0, spaceAfter: 0 }),
          [
            wPara([{ text: 'NGƯỜI ĐẠI DIỆN THEO PHÁP LUẬT', bold: true, size: 24 }], {
              align: 'center',
              spaceBefore: 0,
              spaceAfter: 20,
            }),
            wPara([{ text: 'CỦA DOANH NGHIỆP', bold: true, size: 24 }], {
              align: 'center',
              spaceBefore: 0,
              spaceAfter: 20,
            }),
            wPara([{ text: '(Ký, ghi họ tên)', italic: true, size: 24 }], {
              align: 'center',
              spaceBefore: 0,
              spaceAfter: 2880,
            }),
            wPara([{ text: '{{ndd_ho_ten|upper}}', size: 26 }], {
              align: 'center',
              spaceBefore: 0,
              spaceAfter: 120,
            }),
          ].join(''),
        ],
      ],
      { bordered: false, headerRow: false, colWidths: [3800, 5700] }
    ),
  ].join('');

  return buildMinimalDocx(body);
}

/**
 * Tạo bộ biểu mẫu Word khởi tạo chuẩn để người dùng sử dụng hoặc thay thế ngay
 */
export function buildDefaultTemplates(): BieuMauWord[] {
  const now = new Date().toISOString();
  const defs: Array<{
    id: string;
    ten_bieu_mau: string;
    nhom: BieuMauWord['nhom'];
    hau_to_file: string;
    ap_dung_nghiep_vu: NonNullable<BieuMauWord['ap_dung_nghiep_vu']>;
    can_cu_phap_ly: string;
    phien_ban: string;
    ngay_ap_dung: string;
    ten_file_goc: string;
    buffer: ArrayBuffer;
  }> = [
    {
      id: 'tpl_giay_de_nghi_v1',
      ten_bieu_mau: 'Giấy đề nghị đăng ký doanh nghiệp (Đa loại hình)',
      nhom: 'GIAY_DE_NGHI',
      hau_to_file: 'GiayDeNghi',
      ap_dung_nghiep_vu: ['THANH_LAP_MOI'],
      can_cu_phap_ly: 'Thông tư 68/2025/TT-BTC (Sở Tài chính - Phòng ĐKKD)',
      phien_ban: 'v1.1-2025',
      ngay_ap_dung: '2025-07-01',
      ten_file_goc: 'Mau_GiayDeNghi_DKDN.docx',
      buffer: createGiayDeNghiBuffer(),
    },
    {
      id: 'tpl_dieu_le_v1',
      ten_bieu_mau: 'Điều lệ công ty (TNHH / Cổ phần)',
      nhom: 'DIEU_LE',
      hau_to_file: 'DieuLe',
      ap_dung_nghiep_vu: ['THANH_LAP_MOI', 'THAY_DOI_NOI_DUNG'],
      can_cu_phap_ly: 'Luật Doanh nghiệp sửa đổi 2025',
      phien_ban: 'v1.1-2025',
      ngay_ap_dung: '2025-07-01',
      ten_file_goc: 'Mau_DieuLe_CongTy.docx',
      buffer: createDieuLeBuffer(),
    },
    {
      id: 'tpl_danh_sach_tv_v1',
      ten_bieu_mau: 'Danh sách thành viên / Cổ đông sáng lập',
      nhom: 'DANH_SACH_TV_CD',
      hau_to_file: 'DanhSachThanhVien',
      ap_dung_nghiep_vu: ['THANH_LAP_MOI', 'THAY_DOI_NOI_DUNG'],
      can_cu_phap_ly: 'Thông tư 68/2025/TT-BTC (Phụ lục danh sách)',
      phien_ban: 'v1.1-2025',
      ngay_ap_dung: '2025-07-01',
      ten_file_goc: 'Mau_DanhSachThanhVien.docx',
      buffer: createDanhSachThanhVienBuffer(),
    },
    {
      id: 'tpl_chu_so_huu_huong_loi_v1',
      ten_bieu_mau: 'Danh sách chủ sở hữu hưởng lợi',
      nhom: 'CHU_SO_HUU_HUONG_LOI',
      hau_to_file: 'ChuSoHuuHuongLoi',
      ap_dung_nghiep_vu: ['THANH_LAP_MOI', 'THAY_DOI_NOI_DUNG'],
      can_cu_phap_ly: 'Nghị định 168/2025/NĐ-CP & Thông tư 68/2025/TT-BTC',
      phien_ban: 'v1.1-2025',
      ngay_ap_dung: '2025-07-01',
      ten_file_goc: 'Mau_ChuSoHuuHuongLoi.docx',
      buffer: createChuSoHuuHuongLoiBuffer(),
    },
    {
      id: 'tpl_giay_uy_quyen_v1',
      ten_bieu_mau: 'Giấy ủy quyền nộp hồ sơ ĐKDN',
      nhom: 'GIAY_UY_QUYEN',
      hau_to_file: 'GiayUyQuyen',
      ap_dung_nghiep_vu: ['THANH_LAP_MOI', 'THAY_DOI_NOI_DUNG', 'TAM_NGUNG', 'GIAI_THE', 'THUE_HAI_QUAN'],
      can_cu_phap_ly: 'Bộ luật Dân sự 2015 & Nghị định ĐKDN',
      phien_ban: 'v1.2-2026',
      ngay_ap_dung: '2025-07-01',
      ten_file_goc: 'Mau_GiayUyQuyen.docx',
      buffer: createGiayUyQuyenBuffer(),
    },
    {
      id: 'tpl_mau_56_hai_quan_v1',
      ten_bieu_mau: 'Mẫu số 56 Hải quan — Đề nghị xác nhận hoàn thành nghĩa vụ nộp thuế',
      nhom: 'KHAC',
      hau_to_file: 'Mau56_HaiQuan',
      ap_dung_nghiep_vu: ['GIAI_THE', 'THUE_HAI_QUAN'],
      can_cu_phap_ly: 'Thông tư số 86/2026/TT-BTC ngày 30/06/2026 (Hải quan)',
      phien_ban: 'v1.0-2026',
      ngay_ap_dung: '2026-06-30',
      ten_file_goc: 'Mau_56_HaiQuan_XacNhanNghiaVuThue.docx',
      buffer: createMau56HaiQuanBuffer(),
    },
    {
      id: 'tpl_mau_27_tam_ngung_v1',
      ten_bieu_mau: 'Mẫu số 27 — Thông báo về việc tạm ngừng kinh doanh của doanh nghiệp',
      nhom: 'KHAC',
      hau_to_file: 'Mau27_TamNgung',
      ap_dung_nghiep_vu: ['TAM_NGUNG'],
      can_cu_phap_ly: 'Thông tư 68/2025/TT-BTC (Mẫu số 27 — Tạm ngừng kinh doanh)',
      phien_ban: 'v1.0-2026',
      ngay_ap_dung: '2025-07-01',
      ten_file_goc: 'Mau_27_ThongBao_TamNgungKinhDoanh.docx',
      buffer: createMau27TamNgungBuffer(),
    },
  ];

  const coreTemplates: BieuMauWord[] = defs.map((d) => {
    const inspected = inspectDocxTemplate(d.buffer);
    return {
      id: d.id,
      ten_bieu_mau: d.ten_bieu_mau,
      nhom: d.nhom,
      hau_to_file: d.hau_to_file,
      ap_dung_loai_hinh: [],
      ap_dung_nghiep_vu: d.ap_dung_nghiep_vu,
      can_cu_phap_ly: d.can_cu_phap_ly,
      phien_ban: d.phien_ban,
      ngay_ap_dung: d.ngay_ap_dung,
      trang_thai: 'HIEU_LUC',
      la_mau_mac_dinh: true,
      ten_file_goc: d.ten_file_goc,
      kich_thuoc_bytes: d.buffer.byteLength,
      ngay_tai_len: now,
      truong_phat_hien: inspected.truong_phat_hien,
      vong_lap_phat_hien: inspected.vong_lap_phat_hien,
      file_data: d.buffer,
    };
  });

  return [...coreTemplates, ...buildPostIncTemplates()];
}

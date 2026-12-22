/**
 * Bộ 17 biểu mẫu Word (.docx) chuẩn OOXML cho:
 * 1) BỘ HỒ SƠ NỘI BỘ SAU KHI THÀNH LẬP — CÔNG TY TNHH HAI THÀNH VIÊN TRỞ LÊN (8 biểu mẫu)
 * 2) BỘ HỒ SƠ NỘI BỘ SAU KHI THÀNH LẬP — CÔNG TY CỔ PHẦN (10 biểu mẫu, dùng chung Sổ CSH hưởng lợi)
 *
 * Theo Luật Doanh nghiệp số 59/2020/QH14, sửa đổi bổ sung bởi Luật số 03/2022/QH15 và Luật số 76/2025/QH15,
 * Luật Kế toán số 88/2015/QH13 và Nghị định 168/2025/NĐ-CP.
 */

import PizZip from 'pizzip';
import type { BieuMauWord } from '../types/dossier';
import { inspectDocxTemplate } from './docxEngine';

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
  size?: number;
  color?: string;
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

function wPageBreak(): string {
  return '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
}

function wTable(
  rows: string[][],
  opts?: {
    bordered?: boolean;
    headerRow?: boolean;
    colWidths?: number[];
    tableWidth?: number;
  }
): string {
  const bordered = opts?.bordered ?? true;
  const headerRow = opts?.headerRow ?? true;
  const tableWidth = opts?.tableWidth ?? 9500;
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
          const shd =
            isHeader && bordered ? '<w:shd w:val="clear" w:color="auto" w:fill="F1F5F9"/>' : '';
          return `<w:tc><w:tcPr>${tcW}${shd}</w:tcPr>${cellXml}</w:tc>`;
        })
        .join('');
      return `<w:tr>${tcs}</w:tr>`;
    })
    .join('');

  return `<w:tbl><w:tblPr><w:tblW w:w="${tableWidth}" w:type="dxa"/>${borderXml}</w:tblPr>${trs}</w:tbl>`;
}

function buildDocx(bodyInnerXml: string, opts?: { landscape?: boolean }): ArrayBuffer {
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

  const sectPr = opts?.landscape
    ? `<w:sectPr>
        <w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/>
        <w:pgMar w:top="850" w:right="850" w:bottom="850" w:left="1134" w:header="567" w:footer="567" w:gutter="0"/>
      </w:sectPr>`
    : `<w:sectPr>
        <w:pgSz w:w="11906" w:h="16838"/>
        <w:pgMar w:top="1134" w:right="850" w:bottom="1134" w:left="1417" w:header="708" w:footer="708" w:gutter="0"/>
      </w:sectPr>`;

  zip.file(
    'word/document.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    ${bodyInnerXml}
    ${sectPr}
  </w:body>
</w:document>`
  );

  return zip.generate({
    type: 'arraybuffer',
    mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  }) as ArrayBuffer;
}

/** Đầu trang 2 cột chuẩn hành chính: Cơ quan ban hành + Số hiệu (trái) | Quốc hiệu + Ngày ký (phải) */
function wHeader2Col(opts: {
  orgSubtitle?: string;
  docNumberTag?: string;
  landscape?: boolean;
}): string {
  const totalW = opts.landscape ? 14800 : 9500;
  const leftW = opts.landscape ? 6400 : 4200;
  const rightW = totalW - leftW;
  const leftParas = [
    wPara([{ text: '{{ten_cong_ty|upper}}', bold: true, size: 24 }], {
      align: 'center',
      spaceBefore: 0,
      spaceAfter: 20,
    }),
  ];
  if (opts.orgSubtitle) {
    leftParas.push(
      wPara([{ text: opts.orgSubtitle, bold: true, size: 24 }], {
        align: 'center',
        spaceBefore: 0,
        spaceAfter: 20,
      })
    );
  }
  leftParas.push(
    wPara([{ text: '______________', bold: true, size: 22 }], {
      align: 'center',
      spaceBefore: 0,
      spaceAfter: 40,
    })
  );
  if (opts.docNumberTag) {
    leftParas.push(
      wPara([{ text: `Số: ${opts.docNumberTag}`, size: 24 }], {
        align: 'center',
        spaceBefore: 0,
        spaceAfter: 20,
      })
    );
  }

  const rightParas = [
    wPara([{ text: 'CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM', bold: true, size: 24 }], {
      align: 'center',
      spaceBefore: 0,
      spaceAfter: 20,
    }),
    wPara([{ text: 'Độc lập - Tự do - Hạnh phúc', bold: true, underline: true, size: 24 }], {
      align: 'center',
      spaceBefore: 0,
      spaceAfter: 80,
    }),
    wPara([{ text: '{{noi_ky}}, {{ngay_ky|date}}', italic: true, size: 24 }], {
      align: 'center',
      spaceBefore: 0,
      spaceAfter: 20,
    }),
  ];

  return wTable([[leftParas.join(''), rightParas.join('')]], {
    bordered: false,
    headerRow: false,
    colWidths: [leftW, rightW],
    tableWidth: totalW,
  });
}

/** Khối Nơi nhận (trái) + Ký tên (phải, cách 2 inch = 2880 twips) */
function wNoiNhanVaKy(opts: {
  noiNhan: string[];
  chucDanhLines: string[];
  ghiChuKy: string;
  tenNguoiKyTag: string;
}): string {
  const left = [
    wPara([{ text: 'Nơi nhận:', bold: true, italic: true, size: 22 }], {
      align: 'left',
      spaceBefore: 0,
      spaceAfter: 20,
    }),
    ...opts.noiNhan.map((line) =>
      wPara([{ text: line, size: 22 }], { align: 'left', spaceBefore: 0, spaceAfter: 20 })
    ),
  ].join('');

  const right = [
    ...opts.chucDanhLines.map((line) =>
      wPara([{ text: line, bold: true, size: 24 }], {
        align: 'center',
        spaceBefore: 0,
        spaceAfter: 20,
      })
    ),
    wPara([{ text: opts.ghiChuKy, italic: true, size: 22 }], {
      align: 'center',
      spaceBefore: 0,
      spaceAfter: 2880,
    }),
    wPara([{ text: opts.tenNguoiKyTag, bold: true, size: 26 }], {
      align: 'center',
      spaceBefore: 0,
      spaceAfter: 60,
    }),
  ].join('');

  return wTable([[left, right]], {
    bordered: false,
    headerRow: false,
    colWidths: [4000, 5500],
  });
}

/** Khối 2 chữ ký cân đối trái - phải (cách 2 inch = 2880 twips) */
function wHaiChuKy(opts: {
  leftTitle: string;
  leftNote: string;
  leftNameTag: string;
  rightTitle: string;
  rightNote: string;
  rightNameTag: string;
  landscape?: boolean;
}): string {
  const totalW = opts.landscape ? 14800 : 9500;
  const half = Math.floor(totalW / 2);
  const left = [
    wPara([{ text: opts.leftTitle, bold: true, size: 24 }], {
      align: 'center',
      spaceBefore: 0,
      spaceAfter: 20,
    }),
    wPara([{ text: opts.leftNote, italic: true, size: 22 }], {
      align: 'center',
      spaceBefore: 0,
      spaceAfter: 2880,
    }),
    wPara([{ text: opts.leftNameTag, bold: true, size: 26 }], {
      align: 'center',
      spaceBefore: 0,
      spaceAfter: 40,
    }),
  ].join('');

  const right = [
    wPara([{ text: opts.rightTitle, bold: true, size: 24 }], {
      align: 'center',
      spaceBefore: 0,
      spaceAfter: 20,
    }),
    wPara([{ text: opts.rightNote, italic: true, size: 22 }], {
      align: 'center',
      spaceBefore: 0,
      spaceAfter: 2880,
    }),
    wPara([{ text: opts.rightNameTag, bold: true, size: 26 }], {
      align: 'center',
      spaceBefore: 0,
      spaceAfter: 40,
    }),
  ].join('');

  return wTable([[left, right]], {
    bordered: false,
    headerRow: false,
    colWidths: [half, totalW - half],
    tableWidth: totalW,
  });
}

/* ============================================================================
 * PHẦN I: BỘ HỒ SƠ NỘI BỘ SAU KHI THÀNH LẬP — CÔNG TY TNHH 2 THÀNH VIÊN TRỞ LÊN
 * ============================================================================ */

/** 2TV-1. Biên bản họp Hội đồng thành viên lần thứ nhất (Điều 57, 58, 59, 60 Luật DN) */
function create2tvBienBanHopHDTV(): ArrayBuffer {
  const body = [
    wHeader2Col({ orgSubtitle: 'HỘI ĐỒNG THÀNH VIÊN', docNumberTag: '{{so_bb_hop}}' }),
    wPara([{ text: 'BIÊN BẢN HỌP HỘI ĐỒNG THÀNH VIÊN', bold: true, size: 28 }], {
      align: 'center',
      spaceBefore: 160,
      spaceAfter: 30,
    }),
    wPara([{ text: '(Lần thứ nhất)', italic: true, size: 26 }], {
      align: 'center',
      spaceBefore: 0,
      spaceAfter: 140,
    }),

    wPara(['Tên công ty: ', { text: '{{ten_cong_ty|upper}}', bold: true }]),
    wPara([
      'Mã số doanh nghiệp: {{ma_so_doanh_nghiep}} do {{co_quan_tiep_nhan}} cấp lần đầu ngày {{ngay_cap_gcn_dkdn}}.',
    ]),
    wPara(['Địa chỉ trụ sở chính: {{dia_chi_tru_so}}.']),
    wPara([
      'Thời gian: {{gio_bat_dau}} giờ {{phut_bat_dau}} phút, {{ngay_ky|date}}.',
    ]),
    wPara(['Địa điểm: tại trụ sở chính của công ty.']),

    wPara([{ text: 'I. THÀNH PHẦN THAM DỰ', bold: true }], { spaceBefore: 120 }),
    wPara(['{#thanh_vien}'], { spaceBefore: 0, spaceAfter: 0 }),
    wPara([{ text: 'Thành viên {{stt}}: Ông/Bà {{ho_ten|upper}}', bold: true }], {
      spaceBefore: 60,
      spaceAfter: 30,
    }),
    wPara(['Ngày sinh: {{ngay_sinh}}    Quốc tịch: {{quoc_tich}}'], { spaceAfter: 30 }),
    wPara(['Số định danh cá nhân (CCCD/Căn cước): {{so_dinh_danh}}'], { spaceAfter: 30 }),
    wPara(['Địa chỉ liên lạc: {{dia_chi_lien_lac}}'], { spaceAfter: 30 }),
    wPara(['Phần vốn góp: {{so_von_gop|number}} đồng, chiếm {{ty_le_gop_von}} vốn điều lệ.'], {
      spaceAfter: 60,
    }),
    wPara(['{/thanh_vien}'], { spaceBefore: 0, spaceAfter: 40 }),

    wPara(
      [
        'Tổng số thành viên dự họp đại diện ',
        { text: '100% vốn điều lệ', bold: true },
        '. Cuộc họp đủ điều kiện tiến hành theo Điều 58 Luật Doanh nghiệp và Điều lệ công ty.',
      ],
      { align: 'both', firstLineIndent: 567 }
    ),
    wPara([
      'Chủ tọa cuộc họp: Ông/Bà ',
      { text: '{{chu_toa_hop}}', bold: true },
      '        Thư ký: Ông/Bà ',
      { text: '{{thu_ky_hop}}', bold: true },
      '.',
    ]),

    wPara([{ text: 'II. MỤC ĐÍCH, CHƯƠNG TRÌNH VÀ NỘI DUNG HỌP', bold: true }], {
      spaceBefore: 120,
    }),
    wPara(
      [
        'Cuộc họp nhằm thông qua các vấn đề tổ chức, quản lý và vận hành ban đầu của công ty sau khi được cấp Giấy chứng nhận đăng ký doanh nghiệp, gồm các nội dung sau:',
      ],
      { align: 'both', firstLineIndent: 567 }
    ),
    wPara(
      [
        { text: '1. Bầu Chủ tịch Hội đồng thành viên: ', bold: true },
        'Ông/Bà {{chu_tich_hoi_dong}}, nhiệm kỳ {{nhiem_ky_nam}} năm.',
      ],
      { align: 'both' }
    ),
    wPara(
      [
        { text: '2. Bổ nhiệm Giám đốc ', bold: true },
        'kiêm người đại diện theo pháp luật của công ty: Ông/Bà {{ndd_ho_ten}}.',
      ],
      { align: 'both' }
    ),
    wPara(
      [
        { text: '3. Tiến độ góp vốn: ', bold: true },
        'mỗi thành viên góp đủ phần vốn đã cam kết bằng tiền Việt Nam, chuyển khoản vào tài khoản ngân hàng của công ty, chậm nhất trong 90 ngày kể từ ngày được cấp Giấy chứng nhận đăng ký doanh nghiệp (tức trước ngày {{han_gop_von_ngay}}).',
      ],
      { align: 'both' }
    ),
    wPara(
      [
        { text: '4. Mở tài khoản ngân hàng ', bold: true },
        'đứng tên công ty tại Ngân hàng {{ngan_hang_mo_tk}}; đăng ký chữ ký số, hóa đơn điện tử và các thủ tục thuế ban đầu.',
      ],
      { align: 'both' }
    ),
    wPara(
      [
        { text: '5. Chế độ kế toán áp dụng: ', bold: true },
        '{{che_do_ke_toan}}; năm tài chính từ ngày {{nam_tai_chinh_tu}} đến ngày {{nam_tai_chinh_den}}; đơn vị tiền tệ kế toán: đồng Việt Nam.',
      ],
      { align: 'both' }
    ),
    wPara(
      [
        { text: '6. Phương pháp tính thuế GTGT: ', bold: true },
        '{{phuong_phap_tinh_thue_gtgt}}.',
      ],
      { align: 'both' }
    ),
    wPara(
      [
        { text: '7. Bổ nhiệm Kế toán trưởng / Người phụ trách kế toán: ', bold: true },
        'giao Giám đốc quyết định theo quy định của Luật Kế toán.',
      ],
      { align: 'both' }
    ),
    wPara(
      [
        { text: '8. Thông tin chủ sở hữu hưởng lợi: ', bold: true },
        'giao Giám đốc tổ chức thu thập, lưu giữ và cập nhật theo quy định.',
      ],
      { align: 'both' }
    ),

    wPara([{ text: 'III. Ý KIẾN THẢO LUẬN VÀ BIỂU QUYẾT', bold: true }], { spaceBefore: 120 }),
    wPara(
      [
        'Sau khi thảo luận, các thành viên biểu quyết thông qua từng nội dung nêu tại Mục II với kết quả: tán thành {{ty_le_tan_thanh}}% vốn điều lệ dự họp; không tán thành {{ty_le_khong_tan_thanh}}%; ý kiến khác {{ty_le_y_kien_khac}}%.',
      ],
      { align: 'both', firstLineIndent: 567 }
    ),
    wPara(['Ý kiến khác (nếu có): {{y_kien_khac}}.'], { firstLineIndent: 567 }),

    wPara([{ text: 'IV. KẾT LUẬN', bold: true }], { spaceBefore: 120 }),
    wPara(
      [
        'Hội đồng thành viên nhất trí thông qua toàn bộ các nội dung nêu trên. Giao Chủ tịch Hội đồng thành viên ký ban hành Nghị quyết và các quyết định có liên quan.',
      ],
      { align: 'both', firstLineIndent: 567 }
    ),
    wPara(
      [
        'Cuộc họp kết thúc lúc {{gio_ket_thuc}} giờ {{phut_ket_thuc}} phút cùng ngày. Biên bản được lập thành 03 bản, đã đọc lại cho các thành viên dự họp nghe và cùng thống nhất ký tên.',
      ],
      { align: 'both', firstLineIndent: 567, spaceAfter: 180 }
    ),

    wHaiChuKy({
      leftTitle: 'THƯ KÝ',
      leftNote: '(Ký, ghi rõ họ tên)',
      leftNameTag: '{{thu_ky_hop|upper}}',
      rightTitle: 'CHỦ TỌA',
      rightNote: '(Ký, ghi rõ họ tên)',
      rightNameTag: '{{chu_toa_hop|upper}}',
    }),

    wPara([{ text: 'CÁC THÀNH VIÊN DỰ HỌP', bold: true, size: 24 }], {
      align: 'center',
      spaceBefore: 200,
      spaceAfter: 100,
    }),
    wTable(
      [
        [
          wPara([{ text: 'STT', bold: true, size: 22 }], { align: 'center' }),
          wPara([{ text: 'Họ và tên thành viên', bold: true, size: 22 }], { align: 'center' }),
          wPara([{ text: 'Tỷ lệ vốn góp', bold: true, size: 22 }], { align: 'center' }),
          wPara([{ text: 'Ký, ghi rõ họ tên', bold: true, size: 22 }], { align: 'center' }),
        ],
        [
          wPara([{ text: '{#thanh_vien}{{stt}}', size: 22 }], { align: 'center' }),
          wPara([{ text: '{{ho_ten|upper}}', bold: true, size: 22 }]),
          wPara([{ text: '{{ty_le_gop_von}}', size: 22 }], { align: 'center' }),
          wPara([{ text: '{/thanh_vien}', size: 22 }], { align: 'center', spaceAfter: 600 }),
        ],
      ],
      { bordered: true, headerRow: true, colWidths: [800, 3500, 1700, 3500] }
    ),
  ].join('');

  return buildDocx(body);
}

/** 2TV-2. Nghị quyết Hội đồng thành viên (Điều 59 Luật DN) */
function create2tvNghiQuyetHDTV(): ArrayBuffer {
  const body = [
    wHeader2Col({ orgSubtitle: 'HỘI ĐỒNG THÀNH VIÊN', docNumberTag: '{{so_nghi_quyet}}' }),
    wPara([{ text: 'NGHỊ QUYẾT', bold: true, size: 28 }], {
      align: 'center',
      spaceBefore: 160,
      spaceAfter: 30,
    }),
    wPara([{ text: 'HỘI ĐỒNG THÀNH VIÊN {{ten_cong_ty|upper}}', bold: true, size: 26 }], {
      align: 'center',
      spaceBefore: 0,
      spaceAfter: 140,
    }),

    wPara(
      [
        {
          text: 'Căn cứ Luật Doanh nghiệp số 59/2020/QH14 ngày 17/6/2020, được sửa đổi, bổ sung bởi Luật số 03/2022/QH15 và Luật số 76/2025/QH15;',
          italic: true,
        },
      ],
      { align: 'both', firstLineIndent: 567 }
    ),
    wPara([{ text: 'Căn cứ Điều lệ {{ten_cong_ty|upper}};', italic: true }], {
      align: 'both',
      firstLineIndent: 567,
    }),
    wPara(
      [
        {
          text: 'Căn cứ Biên bản họp Hội đồng thành viên số {{so_bb_hop}} ngày {{ngay_ky_ngan}}.',
          italic: true,
        },
      ],
      { align: 'both', firstLineIndent: 567, spaceAfter: 140 }
    ),

    wPara([{ text: 'QUYẾT NGHỊ:', bold: true, size: 26 }], {
      align: 'center',
      spaceAfter: 120,
    }),

    wPara(
      [
        { text: 'Điều 1. ', bold: true },
        'Bầu Ông/Bà ',
        { text: '{{chu_tich_hoi_dong|upper}}', bold: true },
        ' giữ chức Chủ tịch Hội đồng thành viên, nhiệm kỳ {{nhiem_ky_nam}} năm kể từ ngày ký Nghị quyết này.',
      ],
      { align: 'both', firstLineIndent: 567 }
    ),
    wPara(
      [
        { text: 'Điều 2. ', bold: true },
        'Bổ nhiệm Ông/Bà ',
        { text: '{{ndd_ho_ten|upper}}', bold: true },
        ' giữ chức Giám đốc, là người đại diện theo pháp luật của công ty.',
      ],
      { align: 'both', firstLineIndent: 567 }
    ),
    wPara(
      [
        { text: 'Điều 3. ', bold: true },
        'Các thành viên góp đủ phần vốn đã cam kết bằng tiền Việt Nam, chuyển khoản vào tài khoản của công ty, chậm nhất ngày {{han_gop_von_ngay}}. Công ty cấp Giấy chứng nhận phần vốn góp cho thành viên ngay sau khi thành viên góp đủ vốn.',
      ],
      { align: 'both', firstLineIndent: 567 }
    ),
    wPara(
      [
        { text: 'Điều 4. ', bold: true },
        'Mở tài khoản tại Ngân hàng {{ngan_hang_mo_tk}}; đăng ký chữ ký số, hóa đơn điện tử; áp dụng {{che_do_ke_toan}}, phương pháp tính thuế GTGT {{phuong_phap_tinh_thue_gtgt}}.',
      ],
      { align: 'both', firstLineIndent: 567 }
    ),
    wPara(
      [
        { text: 'Điều 5. ', bold: true },
        'Giao Giám đốc bổ nhiệm Kế toán trưởng / người phụ trách kế toán; lập và lưu giữ Sổ đăng ký thành viên, thông tin chủ sở hữu hưởng lợi theo quy định.',
      ],
      { align: 'both', firstLineIndent: 567 }
    ),
    wPara(
      [
        { text: 'Điều 6. ', bold: true },
        'Nghị quyết có hiệu lực kể từ ngày ký. Các thành viên Hội đồng thành viên, Giám đốc và các cá nhân có liên quan chịu trách nhiệm thi hành Nghị quyết này.',
      ],
      { align: 'both', firstLineIndent: 567, spaceAfter: 200 }
    ),

    wNoiNhanVaKy({
      noiNhan: ['- Các thành viên HĐTV;', '- Giám đốc;', '- Lưu: VT.'],
      chucDanhLines: ['TM. HỘI ĐỒNG THÀNH VIÊN', 'CHỦ TỊCH'],
      ghiChuKy: '(Ký, ghi rõ họ tên, đóng dấu)',
      tenNguoiKyTag: '{{chu_tich_hoi_dong|upper}}',
    }),
  ].join('');

  return buildDocx(body);
}

/** 2TV-3. Quyết định bổ nhiệm Giám đốc — HĐTV (Điều 55, 63 Luật DN) */
function create2tvQuyetDinhGiamDoc(): ArrayBuffer {
  const body = [
    wHeader2Col({ orgSubtitle: 'HỘI ĐỒNG THÀNH VIÊN', docNumberTag: '{{so_qd_bo_nhiem_gd}}' }),
    wPara([{ text: 'QUYẾT ĐỊNH', bold: true, size: 28 }], {
      align: 'center',
      spaceBefore: 160,
      spaceAfter: 30,
    }),
    wPara([{ text: 'Về việc bổ nhiệm Giám đốc', size: 26 }], {
      align: 'center',
      spaceBefore: 0,
      spaceAfter: 60,
    }),
    wPara([{ text: 'HỘI ĐỒNG THÀNH VIÊN {{ten_cong_ty|upper}}', bold: true, size: 26 }], {
      align: 'center',
      spaceBefore: 0,
      spaceAfter: 140,
    }),

    wPara(
      [
        {
          text: 'Căn cứ Luật Doanh nghiệp số 59/2020/QH14, được sửa đổi, bổ sung bởi Luật số 03/2022/QH15 và Luật số 76/2025/QH15;',
          italic: true,
        },
      ],
      { align: 'both', firstLineIndent: 567 }
    ),
    wPara([{ text: 'Căn cứ Điều lệ công ty;', italic: true }], {
      align: 'both',
      firstLineIndent: 567,
    }),
    wPara(
      [
        {
          text: 'Căn cứ Nghị quyết Hội đồng thành viên số {{so_nghi_quyet}} ngày {{ngay_ky_ngan}}.',
          italic: true,
        },
      ],
      { align: 'both', firstLineIndent: 567, spaceAfter: 140 }
    ),

    wPara([{ text: 'QUYẾT ĐỊNH:', bold: true, size: 26 }], {
      align: 'center',
      spaceAfter: 120,
    }),

    wPara(
      [
        { text: 'Điều 1. ', bold: true },
        'Bổ nhiệm Ông/Bà ',
        { text: '{{ndd_ho_ten|upper}}', bold: true },
        ', sinh ngày {{ndd_ngay_sinh}}, số định danh cá nhân {{ndd_so_dinh_danh}}, giữ chức ',
        { text: 'Giám đốc', bold: true },
        ' {{ten_cong_ty|upper}} kể từ ngày {{ngay_bo_nhiem_gd}}.',
      ],
      { align: 'both', firstLineIndent: 567 }
    ),
    wPara(
      [
        { text: 'Điều 2. ', bold: true },
        'Giám đốc là người đại diện theo pháp luật của công ty, điều hành hoạt động kinh doanh hằng ngày, chịu trách nhiệm trước Hội đồng thành viên về việc thực hiện quyền và nghĩa vụ theo Điều 63 Luật Doanh nghiệp và Điều lệ công ty. Thù lao, tiền lương và quyền lợi khác: theo quyết định của Hội đồng thành viên.',
      ],
      { align: 'both', firstLineIndent: 567 }
    ),
    wPara(
      [
        { text: 'Điều 3. ', bold: true },
        'Quyết định có hiệu lực kể từ ngày ký. Hội đồng thành viên, Ông/Bà có tên tại Điều 1 và các bộ phận liên quan chịu trách nhiệm thi hành Quyết định này.',
      ],
      { align: 'both', firstLineIndent: 567, spaceAfter: 200 }
    ),

    wNoiNhanVaKy({
      noiNhan: ['- Như Điều 3;', '- Lưu: VT.'],
      chucDanhLines: ['TM. HỘI ĐỒNG THÀNH VIÊN', 'CHỦ TỊCH'],
      ghiChuKy: '(Ký, ghi rõ họ tên, đóng dấu)',
      tenNguoiKyTag: '{{chu_tich_hoi_dong|upper}}',
    }),
  ].join('');

  return buildDocx(body);
}

/** 2TV-4. Quyết định bổ nhiệm Kế toán trưởng / Người phụ trách kế toán (TNHH 2TV) */
function create2tvQuyetDinhKeToan(): ArrayBuffer {
  const body = [
    wHeader2Col({ docNumberTag: '{{so_qd_bo_nhiem_kt}}' }),
    wPara([{ text: 'QUYẾT ĐỊNH', bold: true, size: 28 }], {
      align: 'center',
      spaceBefore: 160,
      spaceAfter: 30,
    }),
    wPara([{ text: 'Về việc bổ nhiệm {{chuc_danh_ke_toan}}', size: 26 }], {
      align: 'center',
      spaceBefore: 0,
      spaceAfter: 60,
    }),
    wPara([{ text: 'GIÁM ĐỐC {{ten_cong_ty|upper}}', bold: true, size: 26 }], {
      align: 'center',
      spaceBefore: 0,
      spaceAfter: 140,
    }),

    wPara(
      [
        {
          text: 'Căn cứ Luật Kế toán số 88/2015/QH13 và các văn bản hướng dẫn thi hành;',
          italic: true,
        },
      ],
      { align: 'both', firstLineIndent: 567 }
    ),
    wPara(
      [
        {
          text: 'Căn cứ Điều lệ công ty và Nghị quyết Hội đồng thành viên số {{so_nghi_quyet}} ngày {{ngay_ky_ngan}};',
          italic: true,
        },
      ],
      { align: 'both', firstLineIndent: 567 }
    ),
    wPara(
      [
        {
          text: 'Xét năng lực, trình độ chuyên môn của Ông/Bà {{ho_ten_ke_toan_truong}}.',
          italic: true,
        },
      ],
      { align: 'both', firstLineIndent: 567, spaceAfter: 140 }
    ),

    wPara([{ text: 'QUYẾT ĐỊNH:', bold: true, size: 26 }], {
      align: 'center',
      spaceAfter: 120,
    }),

    wPara(
      [
        { text: 'Điều 1. ', bold: true },
        'Bổ nhiệm Ông/Bà ',
        { text: '{{ho_ten_ke_toan_truong|upper}}', bold: true },
        ', số định danh cá nhân {{so_dinh_danh_ke_toan}}, trình độ chuyên môn {{trinh_do_ke_toan}}, giữ chức vụ ',
        { text: '{{chuc_danh_ke_toan}}', bold: true },
        ' của công ty kể từ ngày {{ngay_bo_nhiem_kt}}.',
      ],
      { align: 'both', firstLineIndent: 567 }
    ),
    wPara(
      [
        { text: 'Điều 2. ', bold: true },
        'Ông/Bà có tên tại Điều 1 có trách nhiệm tổ chức công tác kế toán, lập báo cáo tài chính, kê khai thuế và thực hiện các nhiệm vụ, quyền hạn theo quy định của Luật Kế toán. Chế độ lương, phụ cấp: theo hợp đồng lao động và quy chế lương của công ty.',
      ],
      { align: 'both', firstLineIndent: 567 }
    ),
    wPara(
      [
        { text: 'Điều 3. ', bold: true },
        'Quyết định có hiệu lực kể từ ngày ký. Ông/Bà có tên tại Điều 1 và các bộ phận liên quan chịu trách nhiệm thi hành.',
      ],
      { align: 'both', firstLineIndent: 567 }
    ),
    wPara(
      [
        {
          text: 'Ghi chú: Kế toán trưởng phải đáp ứng tiêu chuẩn, điều kiện của Luật Kế toán (có chứng chỉ bồi dưỡng kế toán trưởng, thời gian công tác thực tế về kế toán theo quy định). Công ty siêu nhỏ hoặc chưa đủ điều kiện bổ nhiệm kế toán trưởng thì bổ nhiệm người phụ trách kế toán.',
          italic: true,
          size: 22,
          color: '475569',
        },
      ],
      { align: 'both', firstLineIndent: 567, spaceAfter: 200 }
    ),

    wNoiNhanVaKy({
      noiNhan: ['- Như Điều 3;', '- Lưu: VT, KT.'],
      chucDanhLines: ['GIÁM ĐỐC'],
      ghiChuKy: '(Ký, ghi rõ họ tên, đóng dấu)',
      tenNguoiKyTag: '{{ndd_ho_ten|upper}}',
    }),
  ].join('');

  return buildDocx(body);
}

/** 2TV-5. Biên bản xác nhận góp vốn — lặp tự động cho từng thành viên (Điều 47 Luật DN) */
function create2tvBienBanGopVon(): ArrayBuffer {
  const body = [
    wPara(['{#thanh_vien}'], { spaceBefore: 0, spaceAfter: 0 }),
    wHeader2Col({ docNumberTag: '{{so_bb_gv_tv}}' }),
    wPara([{ text: 'BIÊN BẢN XÁC NHẬN GÓP VỐN', bold: true, size: 28 }], {
      align: 'center',
      spaceBefore: 160,
      spaceAfter: 30,
    }),
    wPara([{ text: '(Lập cho từng thành viên)', italic: true, size: 24 }], {
      align: 'center',
      spaceBefore: 0,
      spaceAfter: 140,
    }),

    wPara(
      [
        'Hôm nay, {{ngay_ky|date}}, tại trụ sở {{ten_cong_ty|upper}}, chúng tôi gồm:',
      ],
      { firstLineIndent: 567 }
    ),
    wPara([{ text: 'Bên nhận vốn góp: {{ten_cong_ty|upper}}', bold: true }]),
    wPara([
      'Mã số doanh nghiệp: {{ma_so_doanh_nghiep}}    Người đại diện: Ông/Bà {{ndd_ho_ten}} – Chức vụ: {{ndd_chuc_danh}}.',
    ]),
    wPara([{ text: 'Bên góp vốn (thành viên): Ông/Bà {{ho_ten|upper}}', bold: true }]),
    wPara([
      'Số định danh cá nhân: {{so_dinh_danh}}    Địa chỉ liên lạc: {{dia_chi_lien_lac}}.',
    ]),
    wPara(['Hai bên cùng xác nhận việc góp vốn như sau:'], { firstLineIndent: 567 }),

    wTable(
      [
        [
          wPara([{ text: 'STT', bold: true, size: 22 }], { align: 'center' }),
          wPara([{ text: 'Nội dung', bold: true, size: 22 }], { align: 'center' }),
          wPara([{ text: 'Theo cam kết', bold: true, size: 22 }], { align: 'center' }),
          wPara([{ text: 'Thực góp', bold: true, size: 22 }], { align: 'center' }),
        ],
        [
          wPara([{ text: '1', size: 22 }], { align: 'center' }),
          wPara([{ text: 'Giá trị phần vốn góp (đồng)', size: 22 }]),
          wPara([{ text: '{{so_von_gop|number}}', size: 22 }], { align: 'right' }),
          wPara([{ text: '{{so_von_thuc_gop|number}}', bold: true, size: 22 }], { align: 'right' }),
        ],
        [
          wPara([{ text: '2', size: 22 }], { align: 'center' }),
          wPara([{ text: 'Tỷ lệ trên vốn điều lệ (%)', size: 22 }]),
          wPara([{ text: '{{ty_le_gop_von}}', size: 22 }], { align: 'center' }),
          wPara([{ text: '{{ty_le_thuc_gop}}', bold: true, size: 22 }], { align: 'center' }),
        ],
        [
          wPara([{ text: '3', size: 22 }], { align: 'center' }),
          wPara([{ text: 'Loại tài sản góp vốn', size: 22 }]),
          wPara([{ text: '{{loai_tai_san_gop}}', size: 22 }], { align: 'center' }),
          wPara([{ text: '{{loai_tai_san_gop}}', size: 22 }], { align: 'center' }),
        ],
        [
          wPara([{ text: '4', size: 22 }], { align: 'center' }),
          wPara([{ text: 'Hình thức góp', size: 22 }]),
          wPara([{ text: '{{hinh_thuc_gop}}', size: 22 }], { align: 'center' }),
          wPara([{ text: '{{hinh_thuc_gop}}', size: 22 }], { align: 'center' }),
        ],
        [
          wPara([{ text: '5', size: 22 }], { align: 'center' }),
          wPara([{ text: 'Chứng từ (số, ngày giấy báo có / ủy nhiệm chi)', size: 22 }]),
          wPara([{ text: '—', size: 22 }], { align: 'center' }),
          wPara([{ text: '{{chung_tu_gop_von}}', size: 22 }], { align: 'center' }),
        ],
        [
          wPara([{ text: '6', size: 22 }], { align: 'center' }),
          wPara([{ text: 'Ngày hoàn thành góp vốn', size: 22 }]),
          wPara([{ text: 'Chậm nhất {{han_gop_von_ngay}}', size: 22 }], { align: 'center' }),
          wPara([{ text: '{{ngay_hoan_thanh_gop}}', size: 22 }], { align: 'center' }),
        ],
      ],
      { bordered: true, headerRow: true, colWidths: [700, 3600, 2600, 2600] }
    ),

    wPara(
      [
        'Bên nhận vốn góp xác nhận thành viên ',
        { text: '{{trang_thai_gop_von}}', bold: true },
        ' phần vốn đã cam kết. Biên bản là căn cứ để công ty cấp Giấy chứng nhận phần vốn góp và ghi vào Sổ đăng ký thành viên. Biên bản lập thành 02 bản, mỗi bên giữ 01 bản.',
      ],
      { align: 'both', firstLineIndent: 567, spaceBefore: 140, spaceAfter: 200 }
    ),

    wHaiChuKy({
      leftTitle: 'BÊN GÓP VỐN',
      leftNote: '(Ký, ghi rõ họ tên)',
      leftNameTag: '{{ho_ten|upper}}',
      rightTitle: 'ĐẠI DIỆN CÔNG TY',
      rightNote: '(Ký, ghi rõ họ tên, đóng dấu)',
      rightNameTag: '{{ndd_ho_ten|upper}}',
    }),

    wPara(['{#khong_phai_cuoi}'], { spaceBefore: 0, spaceAfter: 0 }),
    wPageBreak(),
    wPara(['{/khong_phai_cuoi}'], { spaceBefore: 0, spaceAfter: 0 }),
    wPara(['{/thanh_vien}'], { spaceBefore: 0, spaceAfter: 0 }),
  ].join('');

  return buildDocx(body);
}

/** 2TV-6. Giấy chứng nhận phần vốn góp — lặp tự động cho từng thành viên (Khoản 6 Điều 47 Luật DN) */
function create2tvGiayChungNhanVonGop(): ArrayBuffer {
  const body = [
    wPara(['{#thanh_vien}'], { spaceBefore: 0, spaceAfter: 0 }),
    wHeader2Col({ docNumberTag: '{{so_gcn_von_gop}}' }),
    wPara([{ text: 'GIẤY CHỨNG NHẬN PHẦN VỐN GÓP', bold: true, size: 28 }], {
      align: 'center',
      spaceBefore: 160,
      spaceAfter: 100,
    }),

    wPara(
      [
        {
          text: 'Căn cứ khoản 6 Điều 47 Luật Doanh nghiệp số 59/2020/QH14, được sửa đổi, bổ sung bởi Luật số 03/2022/QH15 và Luật số 76/2025/QH15;',
          italic: true,
        },
      ],
      { align: 'both', firstLineIndent: 567 }
    ),
    wPara(
      [
        {
          text: 'Căn cứ Biên bản xác nhận góp vốn số {{so_bb_gv_tv}} ngày {{ngay_hoan_thanh_gop}}.',
          italic: true,
        },
      ],
      { align: 'both', firstLineIndent: 567, spaceAfter: 120 }
    ),

    wPara([{ text: '{{ten_cong_ty|upper}} CHỨNG NHẬN:', bold: true, size: 26 }], {
      align: 'center',
      spaceAfter: 120,
    }),

    wPara([{ text: 'I. THÔNG TIN CÔNG TY', bold: true }]),
    wPara(['1. Tên công ty: ', { text: '{{ten_cong_ty|upper}}', bold: true }]),
    wPara(['2. Mã số doanh nghiệp: {{ma_so_doanh_nghiep}}']),
    wPara(['3. Địa chỉ trụ sở chính: {{dia_chi_tru_so}}']),
    wPara([
      '4. Vốn điều lệ: ',
      { text: '{{von_dieu_le|number}} đồng', bold: true },
      ' (Bằng chữ: ',
      { text: '{{von_dieu_le_chu}}', italic: true },
      ').',
    ]),

    wPara([{ text: 'II. THÔNG TIN THÀNH VIÊN', bold: true }], { spaceBefore: 100 }),
    wPara(['1. Họ và tên: ', { text: '{{ho_ten|upper}}', bold: true }, '    Ngày sinh: {{ngay_sinh}}']),
    wPara(['2. Quốc tịch: {{quoc_tich}}']),
    wPara([
      '3. Số định danh cá nhân: {{so_dinh_danh}} cấp ngày {{ngay_cap_giay_to}} tại {{noi_cap_giay_to}}.',
    ]),
    wPara(['4. Địa chỉ liên lạc: {{dia_chi_lien_lac}}']),

    wPara([{ text: 'III. PHẦN VỐN GÓP', bold: true }], { spaceBefore: 100 }),
    wPara([
      '1. Giá trị phần vốn góp đã góp đủ: ',
      { text: '{{so_von_thuc_gop|number}} đồng', bold: true },
      ' (Bằng chữ: ',
      { text: '{{so_von_gop_chu}}', italic: true },
      ').',
    ]),
    wPara(['2. Tỷ lệ phần vốn góp: ', { text: '{{ty_le_thuc_gop}}', bold: true }, ' vốn điều lệ.']),
    wPara([
      '3. Loại tài sản góp vốn: {{loai_tai_san_gop}} – Ngày hoàn thành góp vốn: {{ngay_hoan_thanh_gop}}.',
    ]),

    wPara([{ text: 'IV. SỐ VÀ NGÀY CẤP GIẤY CHỨNG NHẬN', bold: true }], { spaceBefore: 100 }),
    wPara(['Số: {{so_gcn_von_gop}} – Cấp {{ngay_ky|date}}.']),
    wPara(
      [
        'Giấy chứng nhận này được lập thành 02 bản: 01 bản giao thành viên, 01 bản lưu tại công ty. Trường hợp bị mất, hư hỏng, thành viên được công ty cấp lại theo trình tự quy định tại Điều lệ.',
      ],
      { align: 'both', firstLineIndent: 567, spaceAfter: 180 }
    ),

    wHaiChuKy({
      leftTitle: 'THÀNH VIÊN NHẬN',
      leftNote: '(Ký, ghi rõ họ tên)',
      leftNameTag: '{{ho_ten|upper}}',
      rightTitle: 'NGƯỜI ĐẠI DIỆN THEO PHÁP LUẬT',
      rightNote: '(Ký, ghi rõ họ tên, đóng dấu)',
      rightNameTag: '{{ndd_ho_ten|upper}}',
    }),

    wPara(['{#khong_phai_cuoi}'], { spaceBefore: 0, spaceAfter: 0 }),
    wPageBreak(),
    wPara(['{/khong_phai_cuoi}'], { spaceBefore: 0, spaceAfter: 0 }),
    wPara(['{/thanh_vien}'], { spaceBefore: 0, spaceAfter: 0 }),
  ].join('');

  return buildDocx(body);
}

/** 2TV-7. Sổ đăng ký thành viên — Khổ ngang A4 (Điều 48 Luật DN) */
function create2tvSoDangKyThanhVien(): ArrayBuffer {
  const body = [
    wHeader2Col({ landscape: true }),
    wPara([{ text: 'SỔ ĐĂNG KÝ THÀNH VIÊN', bold: true, size: 28 }], {
      align: 'center',
      spaceBefore: 120,
      spaceAfter: 20,
    }),
    wPara([{ text: '(Theo Điều 48 Luật Doanh nghiệp)', italic: true, size: 24 }], {
      align: 'center',
      spaceBefore: 0,
      spaceAfter: 100,
    }),
    wPara([
      'Tên công ty: ',
      { text: '{{ten_cong_ty|upper}}', bold: true },
      ' – Mã số doanh nghiệp: {{ma_so_doanh_nghiep}} – Vốn điều lệ: {{von_dieu_le|number}} đồng.',
    ]),
    wPara(['Địa chỉ trụ sở chính: {{dia_chi_tru_so}}.'], { spaceAfter: 100 }),

    wTable(
      [
        [
          wPara([{ text: 'STT', bold: true, size: 20 }], { align: 'center' }),
          wPara([{ text: 'Họ tên thành viên / Tên tổ chức', bold: true, size: 20 }], { align: 'center' }),
          wPara([{ text: 'Ngày sinh, quốc tịch', bold: true, size: 20 }], { align: 'center' }),
          wPara([{ text: 'Số định danh cá nhân / Mã số DN', bold: true, size: 20 }], { align: 'center' }),
          wPara([{ text: 'Địa chỉ liên lạc', bold: true, size: 20 }], { align: 'center' }),
          wPara([{ text: 'Phần vốn góp cam kết (đồng)', bold: true, size: 20 }], { align: 'center' }),
          wPara([{ text: 'Tỷ lệ (%)', bold: true, size: 20 }], { align: 'center' }),
          wPara([{ text: 'Thời hạn góp vốn', bold: true, size: 20 }], { align: 'center' }),
          wPara([{ text: 'Loại tài sản, số lượng', bold: true, size: 20 }], { align: 'center' }),
          wPara([{ text: 'Giá trị từng loại tài sản (đồng)', bold: true, size: 20 }], { align: 'center' }),
          wPara([{ text: 'Thời điểm góp vốn', bold: true, size: 20 }], { align: 'center' }),
          wPara([{ text: 'Số GCN phần vốn góp', bold: true, size: 20 }], { align: 'center' }),
          wPara([{ text: 'Chữ ký', bold: true, size: 20 }], { align: 'center' }),
        ],
        [
          wPara([{ text: '{#thanh_vien}{{stt}}', size: 20 }], { align: 'center' }),
          wPara([{ text: '{{ho_ten|upper}}', bold: true, size: 20 }]),
          wPara([{ text: '{{ngay_sinh}}, {{quoc_tich}}', size: 20 }], { align: 'center' }),
          wPara([{ text: '{{so_dinh_danh}}', size: 20 }], { align: 'center' }),
          wPara([{ text: '{{dia_chi_lien_lac}}', size: 20 }]),
          wPara([{ text: '{{so_von_gop|number}}', size: 20 }], { align: 'right' }),
          wPara([{ text: '{{ty_le_gop_von}}', size: 20 }], { align: 'center' }),
          wPara([{ text: '{{han_gop_von_ngay}}', size: 20 }], { align: 'center' }),
          wPara([{ text: '{{loai_tai_san_gop}}', size: 20 }], { align: 'center' }),
          wPara([{ text: '{{so_von_thuc_gop|number}}', size: 20 }], { align: 'right' }),
          wPara([{ text: '{{ngay_hoan_thanh_gop}}', size: 20 }], { align: 'center' }),
          wPara([{ text: '{{so_gcn_von_gop}}', size: 20 }], { align: 'center' }),
          wPara([{ text: '{/thanh_vien}', size: 20 }], { align: 'center' }),
        ],
        [
          wPara([''], { align: 'center' }),
          wPara([{ text: 'Tổng cộng', bold: true, size: 20 }]),
          wPara(['']),
          wPara(['']),
          wPara(['']),
          wPara([{ text: '{{von_dieu_le|number}}', bold: true, size: 20 }], { align: 'right' }),
          wPara([{ text: '100%', bold: true, size: 20 }], { align: 'center' }),
          wPara(['']),
          wPara(['']),
          wPara([{ text: '{{tong_von_da_gop|number}}', bold: true, size: 20 }], { align: 'right' }),
          wPara(['']),
          wPara(['']),
          wPara(['']),
        ],
      ],
      {
        bordered: true,
        headerRow: true,
        tableWidth: 14800,
        colWidths: [550, 1550, 1050, 1200, 1850, 1250, 700, 1050, 1050, 1250, 1050, 1250, 1000],
      }
    ),

    wPara(
      [
        {
          text: 'Ghi chú: Sổ đăng ký thành viên được lập ngay sau khi được cấp Giấy chứng nhận đăng ký doanh nghiệp; lưu giữ tại trụ sở chính; cập nhật kịp thời khi có thay đổi thành viên, phần vốn góp (chuyển nhượng, thừa kế, tăng/giảm vốn). Mỗi lần thay đổi ghi thêm dòng mới, ghi rõ ngày thay đổi và căn cứ.',
          italic: true,
          size: 20,
          color: '475569',
        },
      ],
      { align: 'both', spaceBefore: 100, spaceAfter: 160 }
    ),

    wHaiChuKy({
      leftTitle: 'NGƯỜI LẬP SỔ',
      leftNote: '(Ký, ghi rõ họ tên)',
      leftNameTag: '{{nguoi_lap_so|upper}}',
      rightTitle: 'NGƯỜI ĐẠI DIỆN THEO PHÁP LUẬT',
      rightNote: '(Ký, ghi rõ họ tên, đóng dấu)',
      rightNameTag: '{{ndd_ho_ten|upper}}',
      landscape: true,
    }),
  ].join('');

  return buildDocx(body, { landscape: true });
}

/* ============================================================================
 * PHẦN II: BỘ HỒ SƠ NỘI BỘ SAU KHI THÀNH LẬP — CÔNG TY CỔ PHẦN (CTCP)
 * ============================================================================ */

/** CP-1. Biên bản họp Đại hội đồng cổ đông lần thứ nhất (Điều 138, 145, 146, 150 Luật DN) */
function createCpBienBanHopDHDCD(): ArrayBuffer {
  const body = [
    wHeader2Col({ orgSubtitle: 'ĐẠI HỘI ĐỒNG CỔ ĐÔNG', docNumberTag: '{{so_bb_hop}}' }),
    wPara([{ text: 'BIÊN BẢN HỌP ĐẠI HỘI ĐỒNG CỔ ĐÔNG', bold: true, size: 28 }], {
      align: 'center',
      spaceBefore: 160,
      spaceAfter: 30,
    }),
    wPara([{ text: '(Lần thứ nhất)', italic: true, size: 26 }], {
      align: 'center',
      spaceBefore: 0,
      spaceAfter: 140,
    }),

    wPara(['Tên công ty: ', { text: '{{ten_cong_ty|upper}}', bold: true }]),
    wPara([
      'Mã số doanh nghiệp: {{ma_so_doanh_nghiep}} do {{co_quan_tiep_nhan}} cấp lần đầu ngày {{ngay_cap_gcn_dkdn}}.',
    ]),
    wPara(['Địa chỉ trụ sở chính: {{dia_chi_tru_so}}.']),
    wPara([
      'Thời gian: {{gio_bat_dau}} giờ {{phut_bat_dau}} phút, {{ngay_ky|date}}. Địa điểm: trụ sở chính công ty.',
    ]),

    wPara([{ text: 'I. THÀNH PHẦN THAM DỰ VÀ KIỂM TRA TƯ CÁCH CỔ ĐÔNG', bold: true }], {
      spaceBefore: 120,
    }),
    wPara(['{#co_dong}'], { spaceBefore: 0, spaceAfter: 0 }),
    wPara([{ text: 'Cổ đông {{stt}}: Ông/Bà/Tổ chức {{ho_ten|upper}}', bold: true }], {
      spaceBefore: 60,
      spaceAfter: 30,
    }),
    wPara(['Số định danh cá nhân / Mã số doanh nghiệp: {{so_dinh_danh}}'], { spaceAfter: 30 }),
    wPara(['Địa chỉ liên lạc: {{dia_chi_lien_lac}}'], { spaceAfter: 30 }),
    wPara(
      [
        'Số cổ phần sở hữu: {{so_co_phan|number}} cổ phần phổ thông, chiếm {{ty_le_gop_von}} tổng số cổ phần có quyền biểu quyết.',
      ],
      { spaceAfter: 60 }
    ),
    wPara(['{/co_dong}'], { spaceBefore: 0, spaceAfter: 40 }),

    wPara(
      [
        'Tổng số cổ đông dự họp: {{tong_so_thanh_vien}} cổ đông, đại diện {{tong_so_co_phan|number}} cổ phần, chiếm 100% tổng số phiếu biểu quyết. Cuộc họp ',
        { text: 'đủ điều kiện tiến hành', bold: true },
        ' theo Điều 145 Luật Doanh nghiệp (trên 50% tổng số phiếu biểu quyết).',
      ],
      { align: 'both', firstLineIndent: 567 }
    ),
    wPara([
      'Chủ tọa: Ông/Bà ',
      { text: '{{chu_toa_hop}}', bold: true },
      '    Thư ký: Ông/Bà ',
      { text: '{{thu_ky_hop}}', bold: true },
      '    Ban kiểm phiếu: ',
      { text: '{{ban_kiem_phieu}}', bold: true },
      '.',
    ]),

    wPara([{ text: 'II. CHƯƠNG TRÌNH VÀ NỘI DUNG HỌP', bold: true }], { spaceBefore: 120 }),
    wPara(
      [
        { text: '1. Bầu thành viên Hội đồng quản trị ', bold: true },
        'nhiệm kỳ {{nhiem_ky_nam}} năm (không quá 05 năm), gồm {{so_tv_hdqt}} thành viên: {{danh_sach_hdqt_text}}.',
      ],
      { align: 'both' }
    ),
    wPara(
      [
        { text: '2. Bầu thành viên Ban kiểm soát (nếu có) ', bold: true },
        'nhiệm kỳ {{nhiem_ky_bks_nam}} năm: {{danh_sach_bks}}.',
      ],
      { align: 'both' }
    ),
    wPara(
      [
        { text: '3. Thanh toán cổ phần: ', bold: true },
        'cổ đông thanh toán đủ số cổ phần đã đăng ký mua bằng tiền Việt Nam, chuyển khoản vào tài khoản của công ty, chậm nhất ngày {{han_gop_von_ngay}} (90 ngày kể từ ngày cấp Giấy chứng nhận đăng ký doanh nghiệp). Mệnh giá cổ phần: {{menh_gia_co_phan|number}} đồng/cổ phần.',
      ],
      { align: 'both' }
    ),
    wPara(
      [
        { text: '4. Thù lao, lương ', bold: true },
        'của thành viên HĐQT, Ban kiểm soát năm {{nam_ky}}: {{thu_lao_hdqt_bks}}.',
      ],
      { align: 'both' }
    ),
    wPara(
      [
        { text: '5. Kế hoạch kinh doanh ', bold: true },
        'năm đầu, chế độ kế toán áp dụng: {{che_do_ke_toan}}, phương pháp tính thuế GTGT: {{phuong_phap_tinh_thue_gtgt}}.',
      ],
      { align: 'both' }
    ),
    wPara(
      [
        { text: '6. Giao HĐQT ', bold: true },
        'tổ chức thực hiện; lập Sổ đăng ký cổ đông, phát hành cổ phiếu và lưu giữ thông tin chủ sở hữu hưởng lợi.',
      ],
      { align: 'both' }
    ),

    wPara([{ text: 'III. KẾT QUẢ BIỂU QUYẾT, BẦU CỬ', bold: true }], { spaceBefore: 120 }),
    wPara(
      [
        'Việc bầu thành viên HĐQT, Ban kiểm soát thực hiện theo phương thức ',
        { text: 'bầu dồn phiếu', bold: true },
        ' (trừ trường hợp Điều lệ có quy định khác). Kết quả bầu cử theo Biên bản kiểm phiếu kèm theo.',
      ],
      { align: 'both', firstLineIndent: 567 }
    ),
    wPara(
      [
        'Các nội dung còn lại được thông qua với tỷ lệ tán thành {{ty_le_tan_thanh}}% tổng số phiếu biểu quyết của cổ đông dự họp; không tán thành {{ty_le_khong_tan_thanh}}%; không có ý kiến {{ty_le_y_kien_khac}}%.',
      ],
      { align: 'both', firstLineIndent: 567 }
    ),
    wPara(
      [
        'Cuộc họp kết thúc lúc {{gio_ket_thuc}} giờ {{phut_ket_thuc}} phút cùng ngày. Biên bản đã được đọc lại, thông qua trước khi bế mạc và lập thành 03 bản.',
      ],
      { align: 'both', firstLineIndent: 567, spaceAfter: 180 }
    ),

    wHaiChuKy({
      leftTitle: 'THƯ KÝ',
      leftNote: '(Ký, ghi rõ họ tên)',
      leftNameTag: '{{thu_ky_hop|upper}}',
      rightTitle: 'CHỦ TỌA',
      rightNote: '(Ký, ghi rõ họ tên)',
      rightNameTag: '{{chu_toa_hop|upper}}',
    }),

    wPara(
      [
        {
          text: 'Ghi chú: Biên bản phải được lập xong và thông qua trước khi kết thúc cuộc họp; gửi cho tất cả cổ đông trong 15 ngày kể từ ngày kết thúc cuộc họp (Điều 150 Luật Doanh nghiệp).',
          italic: true,
          size: 22,
          color: '475569',
        },
      ],
      { align: 'both', spaceBefore: 120 }
    ),
  ].join('');

  return buildDocx(body);
}

/** CP-2. Nghị quyết Đại hội đồng cổ đông (Điều 148, 149 Luật DN) */
function createCpNghiQuyetDHDCD(): ArrayBuffer {
  const body = [
    wHeader2Col({ orgSubtitle: 'ĐẠI HỘI ĐỒNG CỔ ĐÔNG', docNumberTag: '{{so_nghi_quyet}}' }),
    wPara([{ text: 'NGHỊ QUYẾT', bold: true, size: 28 }], {
      align: 'center',
      spaceBefore: 160,
      spaceAfter: 30,
    }),
    wPara([{ text: 'ĐẠI HỘI ĐỒNG CỔ ĐÔNG {{ten_cong_ty|upper}}', bold: true, size: 26 }], {
      align: 'center',
      spaceBefore: 0,
      spaceAfter: 140,
    }),

    wPara(
      [
        {
          text: 'Căn cứ Luật Doanh nghiệp số 59/2020/QH14, được sửa đổi, bổ sung bởi Luật số 03/2022/QH15 và Luật số 76/2025/QH15;',
          italic: true,
        },
      ],
      { align: 'both', firstLineIndent: 567 }
    ),
    wPara([{ text: 'Căn cứ Điều lệ {{ten_cong_ty|upper}};', italic: true }], {
      align: 'both',
      firstLineIndent: 567,
    }),
    wPara(
      [
        {
          text: 'Căn cứ Biên bản họp Đại hội đồng cổ đông số {{so_bb_hop}} ngày {{ngay_ky_ngan}}.',
          italic: true,
        },
      ],
      { align: 'both', firstLineIndent: 567, spaceAfter: 140 }
    ),

    wPara([{ text: 'QUYẾT NGHỊ:', bold: true, size: 26 }], {
      align: 'center',
      spaceAfter: 120,
    }),

    wPara(
      [
        { text: 'Điều 1. ', bold: true },
        'Thông qua danh sách thành viên Hội đồng quản trị nhiệm kỳ {{nhiem_ky_tu_nam}}–{{nhiem_ky_den_nam}}, gồm: {{danh_sach_hdqt_text}}.',
      ],
      { align: 'both', firstLineIndent: 567 }
    ),
    wPara(
      [
        { text: 'Điều 2. ', bold: true },
        'Thông qua danh sách thành viên Ban kiểm soát (nếu có): {{danh_sach_bks}}.',
      ],
      { align: 'both', firstLineIndent: 567 }
    ),
    wPara(
      [
        { text: 'Điều 3. ', bold: true },
        'Cổ đông thanh toán đủ số cổ phần đã đăng ký mua chậm nhất ngày {{han_gop_von_ngay}}; công ty phát hành cổ phiếu và ghi Sổ đăng ký cổ đông sau khi cổ đông thanh toán đủ.',
      ],
      { align: 'both', firstLineIndent: 567 }
    ),
    wPara(
      [
        { text: 'Điều 4. ', bold: true },
        'Thông qua mức thù lao của HĐQT, Ban kiểm soát ({{thu_lao_hdqt_bks}}) và kế hoạch kinh doanh năm {{nam_ky}} như Biên bản họp.',
      ],
      { align: 'both', firstLineIndent: 567 }
    ),
    wPara(
      [
        { text: 'Điều 5. ', bold: true },
        'Giao Hội đồng quản trị tổ chức thực hiện Nghị quyết này. Nghị quyết có hiệu lực kể từ ngày ký.',
      ],
      { align: 'both', firstLineIndent: 567, spaceAfter: 200 }
    ),

    wNoiNhanVaKy({
      noiNhan: ['- Các cổ đông;', '- HĐQT, Ban kiểm soát;', '- Lưu: VT.'],
      chucDanhLines: ['TM. ĐẠI HỘI ĐỒNG CỔ ĐÔNG', 'CHỦ TỌA'],
      ghiChuKy: '(Ký, ghi rõ họ tên, đóng dấu)',
      tenNguoiKyTag: '{{chu_toa_hop|upper}}',
    }),
  ].join('');

  return buildDocx(body);
}

/** CP-3. Biên bản họp Hội đồng quản trị lần thứ nhất (Điều 156, 157, 158 Luật DN) */
function createCpBienBanHopHDQT(): ArrayBuffer {
  const body = [
    wHeader2Col({ orgSubtitle: 'HỘI ĐỒNG QUẢN TRỊ', docNumberTag: '{{so_bb_hdqt}}' }),
    wPara([{ text: 'BIÊN BẢN HỌP HỘI ĐỒNG QUẢN TRỊ', bold: true, size: 28 }], {
      align: 'center',
      spaceBefore: 160,
      spaceAfter: 30,
    }),
    wPara([{ text: '(Lần thứ nhất)', italic: true, size: 26 }], {
      align: 'center',
      spaceBefore: 0,
      spaceAfter: 140,
    }),

    wPara([
      'Tên công ty: ',
      { text: '{{ten_cong_ty|upper}}', bold: true },
      ' – Mã số doanh nghiệp: {{ma_so_doanh_nghiep}}.',
    ]),
    wPara([
      'Thời gian: {{gio_bat_dau_hdqt}} giờ {{phut_bat_dau_hdqt}} phút, {{ngay_ky|date}}. Địa điểm: trụ sở chính công ty.',
    ]),

    wPara([{ text: 'I. THÀNH PHẦN THAM DỰ', bold: true }], { spaceBefore: 120 }),
    wPara(['Thành viên HĐQT: {{danh_sach_hdqt_text}}.']),
    wPara(
      [
        'Số thành viên dự họp: {{so_tv_hdqt}}/{{so_tv_hdqt}} thành viên (đạt từ ba phần tư tổng số thành viên trở lên). Cuộc họp đủ điều kiện tiến hành theo Điều 157 Luật Doanh nghiệp. Cuộc họp lần thứ nhất do thành viên có số phiếu bầu cao nhất triệu tập.',
      ],
      { align: 'both', firstLineIndent: 567 }
    ),
    wPara([
      'Chủ tọa: Ông/Bà ',
      { text: '{{chu_toa_hdqt}}', bold: true },
      '        Thư ký: Ông/Bà ',
      { text: '{{thu_ky_hdqt}}', bold: true },
      '.',
    ]),

    wPara([{ text: 'II. NỘI DUNG HỌP', bold: true }], { spaceBefore: 120 }),
    wPara(
      [
        { text: '1. Bầu Chủ tịch Hội đồng quản trị: ', bold: true },
        'Ông/Bà {{chu_tich_hoi_dong}}.',
      ],
      { align: 'both' }
    ),
    wPara(
      [
        { text: '2. Bổ nhiệm Giám đốc ', bold: true },
        'kiêm người đại diện theo pháp luật của công ty: Ông/Bà {{ndd_ho_ten}}; thời hạn {{thoi_han_bo_nhiem_gd}} năm; mức lương, thù lao: {{muc_luong_gd}}.',
      ],
      { align: 'both' }
    ),
    wPara(
      [
        { text: '3. Mở tài khoản ngân hàng ', bold: true },
        'tại Ngân hàng {{ngan_hang_mo_tk}}; đăng ký chữ ký số, hóa đơn điện tử; đôn đốc cổ đông thanh toán cổ phần đúng hạn.',
      ],
      { align: 'both' }
    ),
    wPara(
      [
        { text: '4. Giao Giám đốc ', bold: true },
        'bổ nhiệm Kế toán trưởng / người phụ trách kế toán; lập Sổ đăng ký cổ đông; thu thập, lưu giữ thông tin chủ sở hữu hưởng lợi.',
      ],
      { align: 'both' }
    ),

    wPara([{ text: 'III. BIỂU QUYẾT', bold: true }], { spaceBefore: 120 }),
    wPara(
      [
        'Các nội dung trên được thông qua với {{so_tv_hdqt}}/{{so_tv_hdqt}} thành viên dự họp tán thành (đạt đa số theo Điều 157 Luật Doanh nghiệp). Cuộc họp kết thúc lúc {{gio_ket_thuc_hdqt}} giờ {{phut_ket_thuc_hdqt}} phút cùng ngày.',
      ],
      { align: 'both', firstLineIndent: 567, spaceAfter: 180 }
    ),

    wHaiChuKy({
      leftTitle: 'THƯ KÝ',
      leftNote: '(Ký, ghi rõ họ tên)',
      leftNameTag: '{{thu_ky_hdqt|upper}}',
      rightTitle: 'CHỦ TỌA',
      rightNote: '(Ký, ghi rõ họ tên)',
      rightNameTag: '{{chu_toa_hdqt|upper}}',
    }),

    wPara([{ text: 'CÁC THÀNH VIÊN HỘI ĐỒNG QUẢN TRỊ DỰ HỌP', bold: true, size: 24 }], {
      align: 'center',
      spaceBefore: 180,
      spaceAfter: 80,
    }),
    wTable(
      [
        [
          wPara([{ text: 'STT', bold: true, size: 22 }], { align: 'center' }),
          wPara([{ text: 'Họ và tên thành viên HĐQT', bold: true, size: 22 }], { align: 'center' }),
          wPara([{ text: 'Ký, ghi rõ họ tên', bold: true, size: 22 }], { align: 'center' }),
        ],
        [
          wPara([{ text: '{#thanh_vien_hdqt}{{stt}}', size: 22 }], { align: 'center' }),
          wPara([{ text: '{{ho_ten|upper}}', bold: true, size: 22 }]),
          wPara([{ text: '{/thanh_vien_hdqt}', size: 22 }], { align: 'center', spaceAfter: 600 }),
        ],
      ],
      { bordered: true, headerRow: true, colWidths: [900, 4600, 4000] }
    ),
    wPara(
      [
        {
          text: 'Chủ tọa, thư ký và các thành viên HĐQT dự họp cùng ký biên bản.',
          italic: true,
          size: 22,
          color: '475569',
        },
      ],
      { spaceBefore: 80 }
    ),
  ].join('');

  return buildDocx(body);
}

/** CP-4. Nghị quyết Hội đồng quản trị (Điều 153, 157 Luật DN) */
function createCpNghiQuyetHDQT(): ArrayBuffer {
  const body = [
    wHeader2Col({ orgSubtitle: 'HỘI ĐỒNG QUẢN TRỊ', docNumberTag: '{{so_nq_hdqt}}' }),
    wPara([{ text: 'NGHỊ QUYẾT', bold: true, size: 28 }], {
      align: 'center',
      spaceBefore: 160,
      spaceAfter: 30,
    }),
    wPara([{ text: 'HỘI ĐỒNG QUẢN TRỊ {{ten_cong_ty|upper}}', bold: true, size: 26 }], {
      align: 'center',
      spaceBefore: 0,
      spaceAfter: 140,
    }),

    wPara(
      [
        {
          text: 'Căn cứ Luật Doanh nghiệp số 59/2020/QH14, được sửa đổi, bổ sung bởi Luật số 03/2022/QH15 và Luật số 76/2025/QH15;',
          italic: true,
        },
      ],
      { align: 'both', firstLineIndent: 567 }
    ),
    wPara(
      [
        {
          text: 'Căn cứ Điều lệ công ty và Nghị quyết Đại hội đồng cổ đông số {{so_nghi_quyet}} ngày {{ngay_ky_ngan}};',
          italic: true,
        },
      ],
      { align: 'both', firstLineIndent: 567 }
    ),
    wPara(
      [
        {
          text: 'Căn cứ Biên bản họp Hội đồng quản trị số {{so_bb_hdqt}} ngày {{ngay_ky_ngan}}.',
          italic: true,
        },
      ],
      { align: 'both', firstLineIndent: 567, spaceAfter: 140 }
    ),

    wPara([{ text: 'QUYẾT NGHỊ:', bold: true, size: 26 }], {
      align: 'center',
      spaceAfter: 120,
    }),

    wPara(
      [
        { text: 'Điều 1. ', bold: true },
        'Bầu Ông/Bà ',
        { text: '{{chu_tich_hoi_dong|upper}}', bold: true },
        ' giữ chức Chủ tịch Hội đồng quản trị nhiệm kỳ {{nhiem_ky_tu_nam}}–{{nhiem_ky_den_nam}}.',
      ],
      { align: 'both', firstLineIndent: 567 }
    ),
    wPara(
      [
        { text: 'Điều 2. ', bold: true },
        'Bổ nhiệm Ông/Bà ',
        { text: '{{ndd_ho_ten|upper}}', bold: true },
        ' giữ chức Giám đốc, là người đại diện theo pháp luật của công ty.',
      ],
      { align: 'both', firstLineIndent: 567 }
    ),
    wPara(
      [
        { text: 'Điều 3. ', bold: true },
        'Mở tài khoản ngân hàng tại Ngân hàng {{ngan_hang_mo_tk}}, đăng ký chữ ký số, hóa đơn điện tử; giao Giám đốc bổ nhiệm Kế toán trưởng / người phụ trách kế toán, lập Sổ đăng ký cổ đông và lưu giữ thông tin chủ sở hữu hưởng lợi.',
      ],
      { align: 'both', firstLineIndent: 567 }
    ),
    wPara(
      [
        { text: 'Điều 4. ', bold: true },
        'Nghị quyết có hiệu lực kể từ ngày ký. Các thành viên HĐQT, Giám đốc và cá nhân liên quan chịu trách nhiệm thi hành.',
      ],
      { align: 'both', firstLineIndent: 567, spaceAfter: 200 }
    ),

    wNoiNhanVaKy({
      noiNhan: ['- Thành viên HĐQT, BKS;', '- Giám đốc;', '- Lưu: VT.'],
      chucDanhLines: ['TM. HỘI ĐỒNG QUẢN TRỊ', 'CHỦ TỊCH'],
      ghiChuKy: '(Ký, ghi rõ họ tên, đóng dấu)',
      tenNguoiKyTag: '{{chu_tich_hoi_dong|upper}}',
    }),
  ].join('');

  return buildDocx(body);
}

/** CP-5. Quyết định bổ nhiệm Giám đốc — HĐQT (Điều 153, 162 Luật DN) */
function createCpQuyetDinhGiamDoc(): ArrayBuffer {
  const body = [
    wHeader2Col({ orgSubtitle: 'HỘI ĐỒNG QUẢN TRỊ', docNumberTag: '{{so_qd_bo_nhiem_gd}}' }),
    wPara([{ text: 'QUYẾT ĐỊNH', bold: true, size: 28 }], {
      align: 'center',
      spaceBefore: 160,
      spaceAfter: 30,
    }),
    wPara([{ text: 'Về việc bổ nhiệm Giám đốc', size: 26 }], {
      align: 'center',
      spaceBefore: 0,
      spaceAfter: 60,
    }),
    wPara([{ text: 'HỘI ĐỒNG QUẢN TRỊ {{ten_cong_ty|upper}}', bold: true, size: 26 }], {
      align: 'center',
      spaceBefore: 0,
      spaceAfter: 140,
    }),

    wPara(
      [
        {
          text: 'Căn cứ Luật Doanh nghiệp số 59/2020/QH14, được sửa đổi, bổ sung bởi Luật số 03/2022/QH15 và Luật số 76/2025/QH15;',
          italic: true,
        },
      ],
      { align: 'both', firstLineIndent: 567 }
    ),
    wPara(
      [
        {
          text: 'Căn cứ Điều lệ công ty và Nghị quyết Hội đồng quản trị số {{so_nq_hdqt}} ngày {{ngay_ky_ngan}}.',
          italic: true,
        },
      ],
      { align: 'both', firstLineIndent: 567, spaceAfter: 140 }
    ),

    wPara([{ text: 'QUYẾT ĐỊNH:', bold: true, size: 26 }], {
      align: 'center',
      spaceAfter: 120,
    }),

    wPara(
      [
        { text: 'Điều 1. ', bold: true },
        'Bổ nhiệm Ông/Bà ',
        { text: '{{ndd_ho_ten|upper}}', bold: true },
        ', sinh ngày {{ndd_ngay_sinh}}, số định danh cá nhân {{ndd_so_dinh_danh}}, giữ chức ',
        { text: 'Giám đốc', bold: true },
        ' {{ten_cong_ty|upper}} kể từ ngày {{ngay_bo_nhiem_gd}}, thời hạn {{thoi_han_bo_nhiem_gd}} năm.',
      ],
      { align: 'both', firstLineIndent: 567 }
    ),
    wPara(
      [
        { text: 'Điều 2. ', bold: true },
        'Giám đốc là người đại diện theo pháp luật, điều hành công việc kinh doanh hằng ngày, chịu sự giám sát của Hội đồng quản trị và thực hiện quyền, nghĩa vụ theo Điều 162 Luật Doanh nghiệp, Điều lệ công ty. Tiền lương, thù lao: {{muc_luong_gd}}.',
      ],
      { align: 'both', firstLineIndent: 567 }
    ),
    wPara(
      [
        { text: 'Điều 3. ', bold: true },
        'Quyết định có hiệu lực kể từ ngày ký. Hội đồng quản trị, Ông/Bà có tên tại Điều 1 và các bộ phận liên quan chịu trách nhiệm thi hành.',
      ],
      { align: 'both', firstLineIndent: 567, spaceAfter: 200 }
    ),

    wNoiNhanVaKy({
      noiNhan: ['- Như Điều 3;', '- Ban kiểm soát;', '- Lưu: VT.'],
      chucDanhLines: ['TM. HỘI ĐỒNG QUẢN TRỊ', 'CHỦ TỊCH'],
      ghiChuKy: '(Ký, ghi rõ họ tên, đóng dấu)',
      tenNguoiKyTag: '{{chu_tich_hoi_dong|upper}}',
    }),
  ].join('');

  return buildDocx(body);
}

/** CP-6. Quyết định bổ nhiệm Kế toán trưởng / Người phụ trách kế toán (CTCP) */
function createCpQuyetDinhKeToan(): ArrayBuffer {
  const body = [
    wHeader2Col({ docNumberTag: '{{so_qd_bo_nhiem_kt}}' }),
    wPara([{ text: 'QUYẾT ĐỊNH', bold: true, size: 28 }], {
      align: 'center',
      spaceBefore: 160,
      spaceAfter: 30,
    }),
    wPara([{ text: 'Về việc bổ nhiệm {{chuc_danh_ke_toan}}', size: 26 }], {
      align: 'center',
      spaceBefore: 0,
      spaceAfter: 60,
    }),
    wPara([{ text: 'GIÁM ĐỐC {{ten_cong_ty|upper}}', bold: true, size: 26 }], {
      align: 'center',
      spaceBefore: 0,
      spaceAfter: 140,
    }),

    wPara(
      [
        {
          text: 'Căn cứ Luật Kế toán số 88/2015/QH13 và các văn bản hướng dẫn thi hành;',
          italic: true,
        },
      ],
      { align: 'both', firstLineIndent: 567 }
    ),
    wPara(
      [
        {
          text: 'Căn cứ Điều lệ công ty và Nghị quyết Hội đồng quản trị số {{so_nq_hdqt}} ngày {{ngay_ky_ngan}}.',
          italic: true,
        },
      ],
      { align: 'both', firstLineIndent: 567, spaceAfter: 140 }
    ),

    wPara([{ text: 'QUYẾT ĐỊNH:', bold: true, size: 26 }], {
      align: 'center',
      spaceAfter: 120,
    }),

    wPara(
      [
        { text: 'Điều 1. ', bold: true },
        'Bổ nhiệm Ông/Bà ',
        { text: '{{ho_ten_ke_toan_truong|upper}}', bold: true },
        ', số định danh cá nhân {{so_dinh_danh_ke_toan}}, trình độ chuyên môn {{trinh_do_ke_toan}}, giữ chức vụ ',
        { text: '{{chuc_danh_ke_toan}}', bold: true },
        ' kể từ ngày {{ngay_bo_nhiem_kt}}.',
      ],
      { align: 'both', firstLineIndent: 567 }
    ),
    wPara(
      [
        { text: 'Điều 2. ', bold: true },
        'Ông/Bà có tên tại Điều 1 tổ chức công tác kế toán, lập báo cáo tài chính, kê khai thuế và thực hiện nhiệm vụ, quyền hạn theo Luật Kế toán. Chế độ lương, phụ cấp theo hợp đồng lao động và quy chế của công ty.',
      ],
      { align: 'both', firstLineIndent: 567 }
    ),
    wPara(
      [
        { text: 'Điều 3. ', bold: true },
        'Quyết định có hiệu lực kể từ ngày ký. Ông/Bà có tên tại Điều 1 và các bộ phận liên quan chịu trách nhiệm thi hành.',
      ],
      { align: 'both', firstLineIndent: 567 }
    ),
    wPara(
      [
        {
          text: 'Ghi chú: Nếu Điều lệ quy định HĐQT bổ nhiệm Kế toán trưởng thì đổi cơ quan ban hành thành Hội đồng quản trị. Kế toán trưởng phải đáp ứng tiêu chuẩn, điều kiện theo Luật Kế toán.',
          italic: true,
          size: 22,
          color: '475569',
        },
      ],
      { align: 'both', firstLineIndent: 567, spaceAfter: 200 }
    ),

    wNoiNhanVaKy({
      noiNhan: ['- Như Điều 3;', '- Lưu: VT, KT.'],
      chucDanhLines: ['GIÁM ĐỐC'],
      ghiChuKy: '(Ký, ghi rõ họ tên, đóng dấu)',
      tenNguoiKyTag: '{{ndd_ho_ten|upper}}',
    }),
  ].join('');

  return buildDocx(body);
}

/** CP-7. Biên bản xác nhận thanh toán cổ phần — lặp tự động từng cổ đông (Điều 113 Luật DN) */
function createCpBienBanThanhToanCoPhan(): ArrayBuffer {
  const body = [
    wPara(['{#co_dong}'], { spaceBefore: 0, spaceAfter: 0 }),
    wHeader2Col({ docNumberTag: '{{so_bb_ttcp_cd}}' }),
    wPara([{ text: 'BIÊN BẢN XÁC NHẬN THANH TOÁN CỔ PHẦN', bold: true, size: 28 }], {
      align: 'center',
      spaceBefore: 160,
      spaceAfter: 30,
    }),
    wPara([{ text: '(Lập cho từng cổ đông)', italic: true, size: 24 }], {
      align: 'center',
      spaceBefore: 0,
      spaceAfter: 140,
    }),

    wPara(['Hôm nay, {{ngay_ky|date}}, tại trụ sở {{ten_cong_ty|upper}}, chúng tôi gồm:'], {
      firstLineIndent: 567,
    }),
    wPara([
      { text: 'Công ty: {{ten_cong_ty|upper}}', bold: true },
      ' – Mã số doanh nghiệp: {{ma_so_doanh_nghiep}}.',
    ]),
    wPara(['Người đại diện: Ông/Bà {{ndd_ho_ten}} – Chức vụ: {{ndd_chuc_danh}}.']),
    wPara([{ text: 'Cổ đông: Ông/Bà/Tổ chức {{ho_ten|upper}}', bold: true }]),
    wPara([
      'Số định danh cá nhân / Mã số doanh nghiệp: {{so_dinh_danh}}    Địa chỉ liên lạc: {{dia_chi_lien_lac}}.',
    ]),
    wPara(['Hai bên cùng xác nhận việc thanh toán cổ phần như sau:'], { firstLineIndent: 567 }),

    wTable(
      [
        [
          wPara([{ text: 'STT', bold: true, size: 22 }], { align: 'center' }),
          wPara([{ text: 'Nội dung', bold: true, size: 22 }], { align: 'center' }),
          wPara([{ text: 'Theo đăng ký mua', bold: true, size: 22 }], { align: 'center' }),
          wPara([{ text: 'Thực thanh toán', bold: true, size: 22 }], { align: 'center' }),
        ],
        [
          wPara([{ text: '1', size: 22 }], { align: 'center' }),
          wPara([{ text: 'Loại cổ phần', size: 22 }]),
          wPara([{ text: '{{loai_co_phan}}', size: 22 }], { align: 'center' }),
          wPara([{ text: '{{loai_co_phan}}', size: 22 }], { align: 'center' }),
        ],
        [
          wPara([{ text: '2', size: 22 }], { align: 'center' }),
          wPara([{ text: 'Số lượng cổ phần', size: 22 }]),
          wPara([{ text: '{{so_co_phan|number}}', size: 22 }], { align: 'right' }),
          wPara([{ text: '{{so_co_phan_thuc_tt|number}}', bold: true, size: 22 }], { align: 'right' }),
        ],
        [
          wPara([{ text: '3', size: 22 }], { align: 'center' }),
          wPara([{ text: 'Mệnh giá (đồng/cổ phần)', size: 22 }]),
          wPara([{ text: '{{menh_gia_co_phan|number}}', size: 22 }], { align: 'right' }),
          wPara([{ text: '{{menh_gia_co_phan|number}}', size: 22 }], { align: 'right' }),
        ],
        [
          wPara([{ text: '4', size: 22 }], { align: 'center' }),
          wPara([{ text: 'Tổng giá trị (đồng)', size: 22 }]),
          wPara([{ text: '{{so_von_gop|number}}', size: 22 }], { align: 'right' }),
          wPara([{ text: '{{so_von_thuc_gop|number}}', bold: true, size: 22 }], { align: 'right' }),
        ],
        [
          wPara([{ text: '5', size: 22 }], { align: 'center' }),
          wPara([{ text: 'Tỷ lệ trên vốn điều lệ (%)', size: 22 }]),
          wPara([{ text: '{{ty_le_gop_von}}', size: 22 }], { align: 'center' }),
          wPara([{ text: '{{ty_le_thuc_gop}}', bold: true, size: 22 }], { align: 'center' }),
        ],
        [
          wPara([{ text: '6', size: 22 }], { align: 'center' }),
          wPara([{ text: 'Hình thức thanh toán', size: 22 }]),
          wPara([{ text: '{{hinh_thuc_gop}}', size: 22 }], { align: 'center' }),
          wPara([{ text: '{{hinh_thuc_gop}}', size: 22 }], { align: 'center' }),
        ],
        [
          wPara([{ text: '7', size: 22 }], { align: 'center' }),
          wPara([{ text: 'Chứng từ (số, ngày giấy báo có)', size: 22 }]),
          wPara([{ text: '—', size: 22 }], { align: 'center' }),
          wPara([{ text: '{{chung_tu_gop_von}}', size: 22 }], { align: 'center' }),
        ],
        [
          wPara([{ text: '8', size: 22 }], { align: 'center' }),
          wPara([{ text: 'Ngày hoàn thành thanh toán', size: 22 }]),
          wPara([{ text: 'Chậm nhất {{han_gop_von_ngay}}', size: 22 }], { align: 'center' }),
          wPara([{ text: '{{ngay_hoan_thanh_gop}}', size: 22 }], { align: 'center' }),
        ],
      ],
      { bordered: true, headerRow: true, colWidths: [700, 3600, 2600, 2600] }
    ),

    wPara(
      [
        'Công ty xác nhận cổ đông ',
        { text: '{{trang_thai_tt_cp}}', bold: true },
        ' số cổ phần đã đăng ký mua. Biên bản là căn cứ để công ty phát hành cổ phiếu và ghi Sổ đăng ký cổ đông. Lập thành 02 bản, mỗi bên giữ 01 bản.',
      ],
      { align: 'both', firstLineIndent: 567, spaceBefore: 140, spaceAfter: 200 }
    ),

    wHaiChuKy({
      leftTitle: 'CỔ ĐÔNG',
      leftNote: '(Ký, ghi rõ họ tên)',
      leftNameTag: '{{ho_ten|upper}}',
      rightTitle: 'ĐẠI DIỆN CÔNG TY',
      rightNote: '(Ký, ghi rõ họ tên, đóng dấu)',
      rightNameTag: '{{ndd_ho_ten|upper}}',
    }),

    wPara(['{#khong_phai_cuoi}'], { spaceBefore: 0, spaceAfter: 0 }),
    wPageBreak(),
    wPara(['{/khong_phai_cuoi}'], { spaceBefore: 0, spaceAfter: 0 }),
    wPara(['{/co_dong}'], { spaceBefore: 0, spaceAfter: 0 }),
  ].join('');

  return buildDocx(body);
}

/** CP-8. Cổ phiếu (Giấy chứng nhận sở hữu cổ phần) — lặp từng cổ đông (Điều 121 Luật DN) */
function createCpCoPhieu(): ArrayBuffer {
  const body = [
    wPara(['{#co_dong}'], { spaceBefore: 0, spaceAfter: 0 }),
    wHeader2Col({ docNumberTag: '{{so_co_phieu}}' }),
    wPara([{ text: 'CỔ PHIẾU', bold: true, size: 28 }], {
      align: 'center',
      spaceBefore: 160,
      spaceAfter: 20,
    }),
    wPara([{ text: '(Giấy chứng nhận sở hữu cổ phần)', italic: true, size: 24 }], {
      align: 'center',
      spaceBefore: 0,
      spaceAfter: 120,
    }),

    wPara(
      [
        {
          text: 'Căn cứ Điều 121 Luật Doanh nghiệp số 59/2020/QH14, được sửa đổi, bổ sung bởi Luật số 03/2022/QH15 và Luật số 76/2025/QH15;',
          italic: true,
        },
      ],
      { align: 'both', firstLineIndent: 567 }
    ),
    wPara(
      [
        {
          text: 'Căn cứ Biên bản xác nhận thanh toán cổ phần số {{so_bb_ttcp_cd}} ngày {{ngay_hoan_thanh_gop}}.',
          italic: true,
        },
      ],
      { align: 'both', firstLineIndent: 567, spaceAfter: 120 }
    ),

    wPara([{ text: '{{ten_cong_ty|upper}} CHỨNG NHẬN:', bold: true, size: 26 }], {
      align: 'center',
      spaceAfter: 120,
    }),

    wPara([{ text: 'I. THÔNG TIN CÔNG TY', bold: true }]),
    wPara(['1. Tên công ty: ', { text: '{{ten_cong_ty|upper}}', bold: true }]),
    wPara(['2. Mã số doanh nghiệp: {{ma_so_doanh_nghiep}}']),
    wPara(['3. Địa chỉ trụ sở chính: {{dia_chi_tru_so}}']),
    wPara([
      '4. Vốn điều lệ: ',
      { text: '{{von_dieu_le|number}} đồng', bold: true },
      ', tương ứng ',
      { text: '{{tong_so_co_phan|number}} cổ phần', bold: true },
      '.',
    ]),

    wPara([{ text: 'II. THÔNG TIN CỔ ĐÔNG', bold: true }], { spaceBefore: 100 }),
    wPara(['1. Họ và tên / Tên tổ chức: ', { text: '{{ho_ten|upper}}', bold: true }]),
    wPara(['2. Quốc tịch: {{quoc_tich}}']),
    wPara(['3. Số định danh cá nhân / Mã số doanh nghiệp: {{so_dinh_danh}}']),
    wPara(['4. Địa chỉ liên lạc: {{dia_chi_lien_lac}}']),

    wPara([{ text: 'III. CỔ PHẦN SỞ HỮU', bold: true }], { spaceBefore: 100 }),
    wPara(['1. Loại cổ phần: {{loai_co_phan}}']),
    wPara([
      '2. Số lượng cổ phần: ',
      { text: '{{so_co_phan_thuc_tt|number}} cổ phần', bold: true },
      ' (Bằng chữ: ',
      { text: '{{so_co_phan_chu}}', italic: true },
      ').',
    ]),
    wPara(['3. Mệnh giá mỗi cổ phần: {{menh_gia_co_phan|number}} đồng.']),
    wPara([
      '4. Tổng mệnh giá: ',
      { text: '{{so_von_thuc_gop|number}} đồng', bold: true },
      ' (Bằng chữ: ',
      { text: '{{so_von_gop_chu}}', italic: true },
      ').',
    ]),

    wPara([{ text: 'IV. SỐ ĐĂNG KÝ VÀ NGÀY PHÁT HÀNH', bold: true }], { spaceBefore: 100 }),
    wPara([
      'Số đăng ký tại Sổ đăng ký cổ đông: {{stt_2so}}    Ngày phát hành cổ phiếu: {{ngay_ky_ngan}}.',
    ]),
    wPara(
      [
        {
          text: 'Lưu ý: Cổ phần phổ thông của cổ đông sáng lập bị hạn chế chuyển nhượng trong 03 năm kể từ ngày công ty được cấp Giấy chứng nhận đăng ký doanh nghiệp, theo Điều 120 Luật Doanh nghiệp.',
          italic: true,
          size: 22,
          color: '475569',
        },
      ],
      { align: 'both', spaceAfter: 180 }
    ),

    wHaiChuKy({
      leftTitle: 'CỔ ĐÔNG NHẬN',
      leftNote: '(Ký, ghi rõ họ tên)',
      leftNameTag: '{{ho_ten|upper}}',
      rightTitle: 'NGƯỜI ĐẠI DIỆN THEO PHÁP LUẬT',
      rightNote: '(Ký, ghi rõ họ tên, đóng dấu)',
      rightNameTag: '{{ndd_ho_ten|upper}}',
    }),

    wPara(['{#khong_phai_cuoi}'], { spaceBefore: 0, spaceAfter: 0 }),
    wPageBreak(),
    wPara(['{/khong_phai_cuoi}'], { spaceBefore: 0, spaceAfter: 0 }),
    wPara(['{/co_dong}'], { spaceBefore: 0, spaceAfter: 0 }),
  ].join('');

  return buildDocx(body);
}

/** CP-9. Sổ đăng ký cổ đông — Khổ ngang A4 (Điều 122 Luật DN) */
function createCpSoDangKyCoDong(): ArrayBuffer {
  const body = [
    wHeader2Col({ landscape: true }),
    wPara([{ text: 'SỔ ĐĂNG KÝ CỔ ĐÔNG', bold: true, size: 28 }], {
      align: 'center',
      spaceBefore: 120,
      spaceAfter: 20,
    }),
    wPara([{ text: '(Theo Điều 122 Luật Doanh nghiệp)', italic: true, size: 24 }], {
      align: 'center',
      spaceBefore: 0,
      spaceAfter: 100,
    }),

    wPara([
      'Tên công ty: ',
      { text: '{{ten_cong_ty|upper}}', bold: true },
      ' – Mã số doanh nghiệp: {{ma_so_doanh_nghiep}} – Địa chỉ trụ sở chính: {{dia_chi_tru_so}}.',
    ]),
    wPara([
      'Tổng số cổ phần được quyền chào bán: {{tong_so_co_phan|number}} cổ phần, trong đó cổ phần phổ thông: {{tong_so_co_phan|number}} cổ phần; cổ phần ưu đãi (nếu có): {{co_phan_uu_dai|number}} cổ phần.',
    ]),
    wPara(
      [
        'Tổng số cổ phần đã bán: {{tong_so_co_phan_da_ban|number}} cổ phần – Giá trị vốn cổ phần đã góp: {{tong_von_da_gop|number}} đồng.',
      ],
      { spaceAfter: 100 }
    ),

    wTable(
      [
        [
          wPara([{ text: 'STT', bold: true, size: 20 }], { align: 'center' }),
          wPara([{ text: 'Họ tên cổ đông / Tên tổ chức', bold: true, size: 20 }], { align: 'center' }),
          wPara([{ text: 'Quốc tịch', bold: true, size: 20 }], { align: 'center' }),
          wPara([{ text: 'Số định danh cá nhân / Mã số DN', bold: true, size: 20 }], { align: 'center' }),
          wPara([{ text: 'Địa chỉ liên lạc', bold: true, size: 20 }], { align: 'center' }),
          wPara([{ text: 'Loại cổ phần', bold: true, size: 20 }], { align: 'center' }),
          wPara([{ text: 'Số lượng cổ phần', bold: true, size: 20 }], { align: 'center' }),
          wPara([{ text: 'Giá trị (đồng)', bold: true, size: 20 }], { align: 'center' }),
          wPara([{ text: 'Tỷ lệ (%)', bold: true, size: 20 }], { align: 'center' }),
          wPara([{ text: 'Ngày đăng ký cổ phần', bold: true, size: 20 }], { align: 'center' }),
          wPara([{ text: 'Số cổ phiếu', bold: true, size: 20 }], { align: 'center' }),
          wPara([{ text: 'Chữ ký', bold: true, size: 20 }], { align: 'center' }),
        ],
        [
          wPara([{ text: '{#co_dong}{{stt}}', size: 20 }], { align: 'center' }),
          wPara([{ text: '{{ho_ten|upper}}', bold: true, size: 20 }]),
          wPara([{ text: '{{quoc_tich}}', size: 20 }], { align: 'center' }),
          wPara([{ text: '{{so_dinh_danh}}', size: 20 }], { align: 'center' }),
          wPara([{ text: '{{dia_chi_lien_lac}}', size: 20 }]),
          wPara([{ text: '{{loai_co_phan}}', size: 20 }], { align: 'center' }),
          wPara([{ text: '{{so_co_phan_thuc_tt|number}}', size: 20 }], { align: 'right' }),
          wPara([{ text: '{{so_von_thuc_gop|number}}', size: 20 }], { align: 'right' }),
          wPara([{ text: '{{ty_le_thuc_gop}}', size: 20 }], { align: 'center' }),
          wPara([{ text: '{{ngay_dang_ky_so}}', size: 20 }], { align: 'center' }),
          wPara([{ text: '{{so_co_phieu}}', size: 20 }], { align: 'center' }),
          wPara([{ text: '{/co_dong}', size: 20 }], { align: 'center' }),
        ],
        [
          wPara([''], { align: 'center' }),
          wPara([{ text: 'Tổng cộng', bold: true, size: 20 }]),
          wPara(['']),
          wPara(['']),
          wPara(['']),
          wPara(['']),
          wPara([{ text: '{{tong_so_co_phan_da_ban|number}}', bold: true, size: 20 }], { align: 'right' }),
          wPara([{ text: '{{tong_von_da_gop|number}}', bold: true, size: 20 }], { align: 'right' }),
          wPara([{ text: '100%', bold: true, size: 20 }], { align: 'center' }),
          wPara(['']),
          wPara(['']),
          wPara(['']),
        ],
      ],
      {
        bordered: true,
        headerRow: true,
        tableWidth: 14800,
        colWidths: [550, 1750, 900, 1300, 2100, 1150, 1250, 1400, 800, 1150, 1300, 1150],
      }
    ),

    wPara(
      [
        {
          text: 'Ghi chú: Sổ đăng ký cổ đông được lưu giữ tại trụ sở chính hoặc tổ chức lưu ký; cổ đông có quyền kiểm tra, tra cứu, trích lục, sao chép. Khi chuyển nhượng cổ phần, ghi thêm dòng mới với ngày đăng ký và căn cứ thay đổi.',
          italic: true,
          size: 20,
          color: '475569',
        },
      ],
      { align: 'both', spaceBefore: 100, spaceAfter: 160 }
    ),

    wHaiChuKy({
      leftTitle: 'NGƯỜI LẬP SỔ',
      leftNote: '(Ký, ghi rõ họ tên)',
      leftNameTag: '{{nguoi_lap_so|upper}}',
      rightTitle: 'NGƯỜI ĐẠI DIỆN THEO PHÁP LUẬT',
      rightNote: '(Ký, ghi rõ họ tên, đóng dấu)',
      rightNameTag: '{{ndd_ho_ten|upper}}',
      landscape: true,
    }),
  ].join('');

  return buildDocx(body, { landscape: true });
}

/* ============================================================================
 * PHẦN III: DÙNG CHUNG CHO CẢ TNHH 2TV & CÔNG TY CỔ PHẦN
 * ============================================================================ */

/** Sổ lưu giữ thông tin chủ sở hữu hưởng lợi — Khổ ngang A4 (Luật số 76/2025/QH15) */
function createSoChuSoHuuHuongLoi(): ArrayBuffer {
  const body = [
    wHeader2Col({ landscape: true }),
    wPara([{ text: 'SỔ LƯU GIỮ THÔNG TIN CHỦ SỞ HỮU HƯỞNG LỢI', bold: true, size: 28 }], {
      align: 'center',
      spaceBefore: 120,
      spaceAfter: 20,
    }),
    wPara(
      [
        {
          text: '(Theo Luật số 76/2025/QH15 sửa đổi, bổ sung Luật Doanh nghiệp)',
          italic: true,
          size: 24,
        },
      ],
      { align: 'center', spaceBefore: 0, spaceAfter: 100 }
    ),

    wPara(
      [
        'Tên công ty: ',
        { text: '{{ten_cong_ty|upper}}', bold: true },
        ' – Mã số doanh nghiệp: {{ma_so_doanh_nghiep}}.',
      ],
      { spaceAfter: 100 }
    ),

    wTable(
      [
        [
          wPara([{ text: 'STT', bold: true, size: 20 }], { align: 'center' }),
          wPara([{ text: 'Họ và tên chủ sở hữu hưởng lợi', bold: true, size: 20 }], { align: 'center' }),
          wPara([{ text: 'Ngày sinh', bold: true, size: 20 }], { align: 'center' }),
          wPara([{ text: 'Quốc tịch', bold: true, size: 20 }], { align: 'center' }),
          wPara([{ text: 'Số định danh cá nhân / hộ chiếu', bold: true, size: 20 }], { align: 'center' }),
          wPara([{ text: 'Địa chỉ liên lạc', bold: true, size: 20 }], { align: 'center' }),
          wPara(
            [
              {
                text: 'Tiêu chí xác định (tỷ lệ sở hữu trực tiếp/gián tiếp, quyền chi phối)',
                bold: true,
                size: 20,
              },
            ],
            { align: 'center' }
          ),
          wPara([{ text: 'Tỷ lệ sở hữu (%)', bold: true, size: 20 }], { align: 'center' }),
          wPara([{ text: 'Ngày xác định / cập nhật', bold: true, size: 20 }], { align: 'center' }),
          wPara([{ text: 'Ghi chú', bold: true, size: 20 }], { align: 'center' }),
        ],
        [
          wPara([{ text: '{#chu_so_huu_huong_loi}{{stt}}', size: 20 }], { align: 'center' }),
          wPara([{ text: '{{ho_ten|upper}}', bold: true, size: 20 }]),
          wPara([{ text: '{{ngay_sinh}}', size: 20 }], { align: 'center' }),
          wPara([{ text: '{{quoc_tich}}', size: 20 }], { align: 'center' }),
          wPara([{ text: '{{so_dinh_danh}}', size: 20 }], { align: 'center' }),
          wPara([{ text: '{{dia_chi_lien_lac}}', size: 20 }]),
          wPara([{ text: '{{quyen_chi_phoi}}', size: 20 }]),
          wPara([{ text: '{{ty_le_so_huu_tong}}', size: 20 }], { align: 'center' }),
          wPara([{ text: '{{ngay_cap_nhat_csh}}', size: 20 }], { align: 'center' }),
          wPara([{ text: '{{ghi_chu}}{/chu_so_huu_huong_loi}', size: 20 }]),
        ],
      ],
      {
        bordered: true,
        headerRow: true,
        tableWidth: 14800,
        colWidths: [600, 1850, 1100, 1000, 1550, 2300, 2600, 1150, 1300, 1350],
      }
    ),

    wPara(
      [
        {
          text: 'Ghi chú: Chủ sở hữu hưởng lợi là cá nhân thực tế sở hữu vốn điều lệ hoặc có quyền chi phối công ty. Đối chiếu tiêu chí xác định cụ thể tại Nghị định 168/2025/NĐ-CP (đã sửa đổi) về đăng ký doanh nghiệp. Thông tin phải được lưu giữ tại công ty, cập nhật khi có thay đổi và cung cấp cho cơ quan nhà nước có thẩm quyền khi được yêu cầu.',
          italic: true,
          size: 20,
          color: '475569',
        },
      ],
      { align: 'both', spaceBefore: 100, spaceAfter: 160 }
    ),

    wHaiChuKy({
      leftTitle: 'NGƯỜI LẬP',
      leftNote: '(Ký, ghi rõ họ tên)',
      leftNameTag: '{{nguoi_lap_so|upper}}',
      rightTitle: 'NGƯỜI ĐẠI DIỆN THEO PHÁP LUẬT',
      rightNote: '(Ký, ghi rõ họ tên, đóng dấu)',
      rightNameTag: '{{ndd_ho_ten|upper}}',
      landscape: true,
    }),
  ].join('');

  return buildDocx(body, { landscape: true });
}

/**
 * Xây dựng toàn bộ 17 biểu mẫu Word thuộc 2 bộ hồ sơ nội bộ sau thành lập
 * (8 mẫu hiển thị cho TNHH 2TV và 10 mẫu hiển thị cho Công ty Cổ phần)
 */
export function buildPostIncTemplates(): BieuMauWord[] {
  const now = new Date().toISOString();

  const defs: Array<{
    id: string;
    ten_bieu_mau: string;
    nhom: BieuMauWord['nhom'];
    hau_to_file: string;
    ap_dung_loai_hinh: BieuMauWord['ap_dung_loai_hinh'];
    ap_dung_nghiep_vu: NonNullable<BieuMauWord['ap_dung_nghiep_vu']>;
    can_cu_phap_ly: string;
    phien_ban: string;
    ngay_ap_dung: string;
    ten_file_goc: string;
    buffer: ArrayBuffer;
  }> = [
    // === BỘ TNHH 2 THÀNH VIÊN TRỞ LÊN (7 mẫu riêng + 1 Sổ CSHHL dùng chung = 8 mẫu) ===
    {
      id: 'tpl_stl_2tv_bb_hdtv_v1',
      ten_bieu_mau: '1. Biên bản họp Hội đồng thành viên lần thứ nhất (TNHH 2TV)',
      nhom: 'BIEN_BAN_HOP',
      hau_to_file: 'SauTL_01_BienBanHopHDTV',
      ap_dung_loai_hinh: ['TNHH_2TV'],
      ap_dung_nghiep_vu: ['SAU_THANH_LAP'],
      can_cu_phap_ly: 'Điều 57, 58, 59, 60 Luật DN (59/2020, 03/2022, 76/2025/QH15)',
      phien_ban: 'v1.0-2026',
      ngay_ap_dung: '2026-12-01',
      ten_file_goc: 'SauTL_TNHH2TV_01_BienBanHopHDTV.docx',
      buffer: create2tvBienBanHopHDTV(),
    },
    {
      id: 'tpl_stl_2tv_nq_hdtv_v1',
      ten_bieu_mau: '2. Nghị quyết Hội đồng thành viên lần thứ nhất (TNHH 2TV)',
      nhom: 'BIEN_BAN_HOP',
      hau_to_file: 'SauTL_02_NghiQuyetHDTV',
      ap_dung_loai_hinh: ['TNHH_2TV'],
      ap_dung_nghiep_vu: ['SAU_THANH_LAP'],
      can_cu_phap_ly: 'Điều 59 Luật DN (59/2020, 03/2022, 76/2025/QH15)',
      phien_ban: 'v1.0-2026',
      ngay_ap_dung: '2026-12-01',
      ten_file_goc: 'SauTL_TNHH2TV_02_NghiQuyetHDTV.docx',
      buffer: create2tvNghiQuyetHDTV(),
    },
    {
      id: 'tpl_stl_2tv_qd_gd_v1',
      ten_bieu_mau: '3. Quyết định bổ nhiệm Giám đốc — HĐTV (TNHH 2TV)',
      nhom: 'QUYET_DINH',
      hau_to_file: 'SauTL_03_QuyetDinhBoNhiemGiamDoc',
      ap_dung_loai_hinh: ['TNHH_2TV'],
      ap_dung_nghiep_vu: ['SAU_THANH_LAP'],
      can_cu_phap_ly: 'Điều 55, 63 Luật DN (59/2020, 03/2022, 76/2025/QH15)',
      phien_ban: 'v1.0-2026',
      ngay_ap_dung: '2026-12-01',
      ten_file_goc: 'SauTL_TNHH2TV_03_QuyetDinhBoNhiemGD.docx',
      buffer: create2tvQuyetDinhGiamDoc(),
    },
    {
      id: 'tpl_stl_2tv_qd_kt_v1',
      ten_bieu_mau: '4. Quyết định bổ nhiệm Kế toán trưởng / Người phụ trách KT (TNHH 2TV)',
      nhom: 'QUYET_DINH',
      hau_to_file: 'SauTL_04_QuyetDinhBoNhiemKeToan',
      ap_dung_loai_hinh: ['TNHH_2TV'],
      ap_dung_nghiep_vu: ['SAU_THANH_LAP'],
      can_cu_phap_ly: 'Luật Kế toán số 88/2015/QH13',
      phien_ban: 'v1.0-2026',
      ngay_ap_dung: '2026-12-01',
      ten_file_goc: 'SauTL_TNHH2TV_04_QuyetDinhBoNhiemKeToan.docx',
      buffer: create2tvQuyetDinhKeToan(),
    },
    {
      id: 'tpl_stl_2tv_bb_gv_v1',
      ten_bieu_mau: '5. Biên bản xác nhận góp vốn — lập cho từng thành viên (TNHH 2TV)',
      nhom: 'SO_NOI_BO',
      hau_to_file: 'SauTL_05_BienBanXacNhanGopVon',
      ap_dung_loai_hinh: ['TNHH_2TV'],
      ap_dung_nghiep_vu: ['SAU_THANH_LAP'],
      can_cu_phap_ly: 'Điều 47 Luật DN (tự động lập đủ trang cho từng thành viên)',
      phien_ban: 'v1.0-2026',
      ngay_ap_dung: '2026-12-01',
      ten_file_goc: 'SauTL_TNHH2TV_05_BienBanXacNhanGopVon.docx',
      buffer: create2tvBienBanGopVon(),
    },
    {
      id: 'tpl_stl_2tv_gcn_pvg_v1',
      ten_bieu_mau: '6. Giấy chứng nhận phần vốn góp — lập cho từng thành viên (TNHH 2TV)',
      nhom: 'SO_NOI_BO',
      hau_to_file: 'SauTL_06_GiayChungNhanPhanVonGop',
      ap_dung_loai_hinh: ['TNHH_2TV'],
      ap_dung_nghiep_vu: ['SAU_THANH_LAP'],
      can_cu_phap_ly: 'Khoản 6 Điều 47 Luật DN (tự động lập đủ trang cho từng thành viên)',
      phien_ban: 'v1.0-2026',
      ngay_ap_dung: '2026-12-01',
      ten_file_goc: 'SauTL_TNHH2TV_06_GiayChungNhanPhanVonGop.docx',
      buffer: create2tvGiayChungNhanVonGop(),
    },
    {
      id: 'tpl_stl_2tv_so_dktv_v1',
      ten_bieu_mau: '7. Sổ đăng ký thành viên — Khổ A4 ngang (TNHH 2TV)',
      nhom: 'SO_NOI_BO',
      hau_to_file: 'SauTL_07_SoDangKyThanhVien',
      ap_dung_loai_hinh: ['TNHH_2TV'],
      ap_dung_nghiep_vu: ['SAU_THANH_LAP'],
      can_cu_phap_ly: 'Điều 48 Luật Doanh nghiệp',
      phien_ban: 'v1.0-2026',
      ngay_ap_dung: '2026-12-01',
      ten_file_goc: 'SauTL_TNHH2TV_07_SoDangKyThanhVien.docx',
      buffer: create2tvSoDangKyThanhVien(),
    },

    // === BỘ CÔNG TY CỔ PHẦN (9 mẫu riêng + 1 Sổ CSHHL dùng chung = 10 mẫu) ===
    {
      id: 'tpl_stl_cp_bb_dhdcd_v1',
      ten_bieu_mau: '1. Biên bản họp Đại hội đồng cổ đông lần thứ nhất (CTCP)',
      nhom: 'BIEN_BAN_HOP',
      hau_to_file: 'SauTL_01_BienBanHopDHDCD',
      ap_dung_loai_hinh: ['CO_PHAN'],
      ap_dung_nghiep_vu: ['SAU_THANH_LAP'],
      can_cu_phap_ly: 'Điều 138, 145, 146, 150 Luật DN (59/2020, 03/2022, 76/2025/QH15)',
      phien_ban: 'v1.0-2026',
      ngay_ap_dung: '2026-12-01',
      ten_file_goc: 'SauTL_CTCP_01_BienBanHopDHDCD.docx',
      buffer: createCpBienBanHopDHDCD(),
    },
    {
      id: 'tpl_stl_cp_nq_dhdcd_v1',
      ten_bieu_mau: '2. Nghị quyết Đại hội đồng cổ đông lần thứ nhất (CTCP)',
      nhom: 'BIEN_BAN_HOP',
      hau_to_file: 'SauTL_02_NghiQuyetDHDCD',
      ap_dung_loai_hinh: ['CO_PHAN'],
      ap_dung_nghiep_vu: ['SAU_THANH_LAP'],
      can_cu_phap_ly: 'Điều 148, 149 Luật DN (59/2020, 03/2022, 76/2025/QH15)',
      phien_ban: 'v1.0-2026',
      ngay_ap_dung: '2026-12-01',
      ten_file_goc: 'SauTL_CTCP_02_NghiQuyetDHDCD.docx',
      buffer: createCpNghiQuyetDHDCD(),
    },
    {
      id: 'tpl_stl_cp_bb_hdqt_v1',
      ten_bieu_mau: '3. Biên bản họp Hội đồng quản trị lần thứ nhất (CTCP)',
      nhom: 'BIEN_BAN_HOP',
      hau_to_file: 'SauTL_03_BienBanHopHDQT',
      ap_dung_loai_hinh: ['CO_PHAN'],
      ap_dung_nghiep_vu: ['SAU_THANH_LAP'],
      can_cu_phap_ly: 'Điều 156, 157, 158 Luật DN (59/2020, 03/2022, 76/2025/QH15)',
      phien_ban: 'v1.0-2026',
      ngay_ap_dung: '2026-12-01',
      ten_file_goc: 'SauTL_CTCP_03_BienBanHopHDQT.docx',
      buffer: createCpBienBanHopHDQT(),
    },
    {
      id: 'tpl_stl_cp_nq_hdqt_v1',
      ten_bieu_mau: '4. Nghị quyết Hội đồng quản trị lần thứ nhất (CTCP)',
      nhom: 'BIEN_BAN_HOP',
      hau_to_file: 'SauTL_04_NghiQuyetHDQT',
      ap_dung_loai_hinh: ['CO_PHAN'],
      ap_dung_nghiep_vu: ['SAU_THANH_LAP'],
      can_cu_phap_ly: 'Điều 153, 157 Luật DN (59/2020, 03/2022, 76/2025/QH15)',
      phien_ban: 'v1.0-2026',
      ngay_ap_dung: '2026-12-01',
      ten_file_goc: 'SauTL_CTCP_04_NghiQuyetHDQT.docx',
      buffer: createCpNghiQuyetHDQT(),
    },
    {
      id: 'tpl_stl_cp_qd_gd_v1',
      ten_bieu_mau: '5. Quyết định bổ nhiệm Giám đốc — HĐQT (CTCP)',
      nhom: 'QUYET_DINH',
      hau_to_file: 'SauTL_05_QuyetDinhBoNhiemGiamDoc',
      ap_dung_loai_hinh: ['CO_PHAN'],
      ap_dung_nghiep_vu: ['SAU_THANH_LAP'],
      can_cu_phap_ly: 'Điều 153, 162 Luật DN (59/2020, 03/2022, 76/2025/QH15)',
      phien_ban: 'v1.0-2026',
      ngay_ap_dung: '2026-12-01',
      ten_file_goc: 'SauTL_CTCP_05_QuyetDinhBoNhiemGD.docx',
      buffer: createCpQuyetDinhGiamDoc(),
    },
    {
      id: 'tpl_stl_cp_qd_kt_v1',
      ten_bieu_mau: '6. Quyết định bổ nhiệm Kế toán trưởng / Người phụ trách KT (CTCP)',
      nhom: 'QUYET_DINH',
      hau_to_file: 'SauTL_06_QuyetDinhBoNhiemKeToan',
      ap_dung_loai_hinh: ['CO_PHAN'],
      ap_dung_nghiep_vu: ['SAU_THANH_LAP'],
      can_cu_phap_ly: 'Luật Kế toán số 88/2015/QH13',
      phien_ban: 'v1.0-2026',
      ngay_ap_dung: '2026-12-01',
      ten_file_goc: 'SauTL_CTCP_06_QuyetDinhBoNhiemKeToan.docx',
      buffer: createCpQuyetDinhKeToan(),
    },
    {
      id: 'tpl_stl_cp_bb_ttcp_v1',
      ten_bieu_mau: '7. Biên bản xác nhận thanh toán cổ phần — lập cho từng cổ đông (CTCP)',
      nhom: 'SO_NOI_BO',
      hau_to_file: 'SauTL_07_BienBanThanhToanCoPhan',
      ap_dung_loai_hinh: ['CO_PHAN'],
      ap_dung_nghiep_vu: ['SAU_THANH_LAP'],
      can_cu_phap_ly: 'Điều 113 Luật DN (tự động lập đủ trang cho từng cổ đông)',
      phien_ban: 'v1.0-2026',
      ngay_ap_dung: '2026-12-01',
      ten_file_goc: 'SauTL_CTCP_07_BienBanThanhToanCoPhan.docx',
      buffer: createCpBienBanThanhToanCoPhan(),
    },
    {
      id: 'tpl_stl_cp_co_phieu_v1',
      ten_bieu_mau: '8. Cổ phiếu — Giấy chứng nhận sở hữu cổ phần cho từng cổ đông (CTCP)',
      nhom: 'SO_NOI_BO',
      hau_to_file: 'SauTL_08_CoPhieu',
      ap_dung_loai_hinh: ['CO_PHAN'],
      ap_dung_nghiep_vu: ['SAU_THANH_LAP'],
      can_cu_phap_ly: 'Điều 121 Luật DN (tự động lập đủ trang cho từng cổ đông)',
      phien_ban: 'v1.0-2026',
      ngay_ap_dung: '2026-12-01',
      ten_file_goc: 'SauTL_CTCP_08_CoPhieu.docx',
      buffer: createCpCoPhieu(),
    },
    {
      id: 'tpl_stl_cp_so_dkcd_v1',
      ten_bieu_mau: '9. Sổ đăng ký cổ đông — Khổ A4 ngang (CTCP)',
      nhom: 'SO_NOI_BO',
      hau_to_file: 'SauTL_09_SoDangKyCoDong',
      ap_dung_loai_hinh: ['CO_PHAN'],
      ap_dung_nghiep_vu: ['SAU_THANH_LAP'],
      can_cu_phap_ly: 'Điều 122 Luật Doanh nghiệp',
      phien_ban: 'v1.0-2026',
      ngay_ap_dung: '2026-12-01',
      ten_file_goc: 'SauTL_CTCP_09_SoDangKyCoDong.docx',
      buffer: createCpSoDangKyCoDong(),
    },

    // === DÙNG CHUNG CHO CẢ TNHH 2TV & CTCP ===
    {
      id: 'tpl_stl_so_cshhl_v1',
      ten_bieu_mau: 'Sổ lưu giữ thông tin chủ sở hữu hưởng lợi — Khổ A4 ngang',
      nhom: 'SO_NOI_BO',
      hau_to_file: 'SauTL_SoLuuGiuChuSoHuuHuongLoi',
      ap_dung_loai_hinh: ['TNHH_2TV', 'CO_PHAN'],
      ap_dung_nghiep_vu: ['SAU_THANH_LAP'],
      can_cu_phap_ly: 'Luật số 76/2025/QH15 & Nghị định 168/2025/NĐ-CP',
      phien_ban: 'v1.0-2026',
      ngay_ap_dung: '2026-12-01',
      ten_file_goc: 'SauTL_SoLuuGiuChuSoHuuHuongLoi.docx',
      buffer: createSoChuSoHuuHuongLoi(),
    },
  ];

  return defs.map((d) => {
    const inspected = inspectDocxTemplate(d.buffer);
    return {
      id: d.id,
      ten_bieu_mau: d.ten_bieu_mau,
      nhom: d.nhom,
      hau_to_file: d.hau_to_file,
      ap_dung_loai_hinh: d.ap_dung_loai_hinh,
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
}

/**
 * Trình tạo file Word mẫu (.docx) chuẩn OOXML khổ A4 dọc (Portrait)
 * cho ĐIỀU LỆ CÔNG TY TRÁCH NHIỆM HỮU HẠN MỘT THÀNH VIÊN
 * (Nhóm Hồ sơ Sở Tài chính — VI Chương, 25 Điều, căn cứ Luật Doanh nghiệp 2020 & Luật số 76/2025/QH15).
 *
 * Cấu trúc khớp mẫu chuẩn:
 *  - Phần đầu: Thông tin Chủ sở hữu (Họ tên, giới tính, ngày sinh, dân tộc, quốc tịch, loại giấy tờ pháp lý,
 *    số CCCD, ngày cấp, nơi cấp, địa chỉ thường trú, địa chỉ liên lạc).
 *  - Chương I (Điều 1 - Điều 8): Phạm vi trách nhiệm, Tên doanh nghiệp, Trụ sở, Chi nhánh/VPĐD,
 *    Bảng ngành nghề kinh doanh 4 cột (STT., Tên ngành kèm chi tiết, Mã ngành, Ngành chính),
 *    Thời gian hoạt động, Con dấu, Người đại diện theo pháp luật (vòng lặp {#nguoi_dai_dien}).
 *  - Chương II (Điều 9 - Điều 13): Vốn điều lệ, Tăng/giảm vốn, Quyền & Nghĩa vụ Chủ sở hữu, Trường hợp đặc biệt.
 *  - Chương III (Điều 14 - Điều 18): Cơ cấu tổ chức quản lý (Chủ tịch Công ty, Giám đốc), nghĩa vụ & thù lao.
 *  - Chương IV (Điều 19 - Điều 20): Năm tài chính, Sổ sách kế toán – Báo cáo tài chính.
 *  - Chương V (Điều 21 - Điều 23): Thành lập, Tổ chức lại, Giải thể & thanh lý tài sản.
 *  - Chương VI (Điều 24 - Điều 25): Hiệu lực & Điều khoản cuối cùng (02 bản) + khung Chủ Sở Hữu ký tên.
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
  size?: number; // half-points (22 = 11pt, 24 = 12pt, 26 = 13pt, 28 = 14pt)
}

function wRun(opt: RunOpt): string {
  const sz = opt.size ?? 26;
  const rPr = [
    '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/>',
    opt.bold ? '<w:b/>' : '',
    opt.italic ? '<w:i/>' : '',
    opt.underline ? '<w:u w:val="single"/>' : '',
    '<w:color w:val="000000"/>',
    `<w:sz w:val="${sz}"/><w:szCs w:val="${sz}"/>`,
  ].join('');
  return `<w:r><w:rPr>${rPr}</w:rPr><w:t xml:space="preserve">${escXml(opt.text)}</w:t></w:r>`;
}

interface ParaOpt {
  align?: 'left' | 'center' | 'right' | 'both';
  spaceBefore?: number;
  spaceAfter?: number;
  line?: number;
  firstLine?: number;
  leftIndent?: number;
  keepNext?: boolean;
}

function wPara(runs: Array<string | RunOpt>, opts?: ParaOpt): string {
  const align = opts?.align ?? 'both';
  const before = opts?.spaceBefore ?? 50;
  const after = opts?.spaceAfter ?? 50;
  const line = opts?.line ?? 264;
  const indParts: string[] = [];
  if (opts?.leftIndent) indParts.push(`w:left="${opts.leftIndent}"`);
  if (opts?.firstLine) indParts.push(`w:firstLine="${opts.firstLine}"`);
  const indXml = indParts.length > 0 ? `<w:ind ${indParts.join(' ')}/>` : '';
  const keepXml = opts?.keepNext ? '<w:keepNext/>' : '';
  const pPr = `<w:pPr>${keepXml}<w:spacing w:before="${before}" w:after="${after}" w:line="${line}" w:lineRule="auto"/>${indXml}<w:jc w:val="${align}"/></w:pPr>`;
  const inner = runs
    .map((r) => (typeof r === 'string' ? wRun({ text: r }) : wRun(r)))
    .join('');
  return `<w:p>${pPr}${inner}</w:p>`;
}

function bodyPara(text: string, opts?: ParaOpt): string {
  return wPara([{ text, size: 26 }], {
    align: 'both',
    firstLine: 567,
    spaceBefore: 35,
    spaceAfter: 50,
    line: 264,
    ...opts,
  });
}

function subPara(text: string): string {
  return wPara([{ text, size: 26 }], {
    align: 'both',
    firstLine: 567,
    leftIndent: 280,
    spaceBefore: 25,
    spaceAfter: 40,
    line: 264,
  });
}

function chapterHeading(chapterNum: string, title: string): string {
  return [
    wPara([{ text: chapterNum, bold: true, size: 26 }], {
      align: 'center',
      spaceBefore: 180,
      spaceAfter: 30,
      keepNext: true,
    }),
    wPara([{ text: title, bold: true, size: 26 }], {
      align: 'center',
      spaceBefore: 0,
      spaceAfter: 100,
      keepNext: true,
    }),
  ].join('');
}

function articleHeading(title: string): string {
  return wPara([{ text: title, bold: true, size: 26 }], {
    align: 'left',
    spaceBefore: 110,
    spaceAfter: 45,
    keepNext: true,
  });
}

function buildBorderedTableXml(colWidths: number[], rowsXml: string[]): string {
  const totalWidth = colWidths.reduce((sum, w) => sum + w, 0);
  const tblGrid = `<w:tblGrid>${colWidths.map((w) => `<w:gridCol w:w="${w}"/>`).join('')}</w:tblGrid>`;
  return `<w:tbl>
    <w:tblPr>
      <w:tblW w:w="${totalWidth}" w:type="dxa"/>
      <w:jc w:val="center"/>
      <w:tblBorders>
        <w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/>
        <w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/>
        <w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/>
        <w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/>
        <w:insideH w:val="single" w:sz="4" w:space="0" w:color="000000"/>
        <w:insideV w:val="single" w:sz="4" w:space="0" w:color="000000"/>
      </w:tblBorders>
      <w:tblCellMar>
        <w:top w:w="50" w:type="dxa"/>
        <w:left w:w="75" w:type="dxa"/>
        <w:bottom w:w="50" w:type="dxa"/>
        <w:right w:w="75" w:type="dxa"/>
      </w:tblCellMar>
      <w:tblLayout w:type="fixed"/>
    </w:tblPr>
    ${tblGrid}
    ${rowsXml.join('')}
  </w:tbl>`;
}

function wCell(width: number, contentXml: string, vAlign: 'top' | 'center' = 'center'): string {
  return `<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/><w:vAlign w:val="${vAlign}"/></w:tcPr>${contentXml}</w:tc>`;
}

function buildBorderlessTwoColXml(leftXml: string, rightXml: string, leftW: number, rightW: number): string {
  return `<w:tbl>
    <w:tblPr>
      <w:tblW w:w="${leftW + rightW}" w:type="dxa"/>
      <w:jc w:val="center"/>
      <w:tblBorders>
        <w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="none"/>
        <w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/>
      </w:tblBorders>
      <w:tblLayout w:type="fixed"/>
    </w:tblPr>
    <w:tblGrid><w:gridCol w:w="${leftW}"/><w:gridCol w:w="${rightW}"/></w:tblGrid>
    <w:tr>
      <w:tc><w:tcPr><w:tcW w:w="${leftW}" w:type="dxa"/><w:vAlign w:val="top"/></w:tcPr>${leftXml}</w:tc>
      <w:tc><w:tcPr><w:tcW w:w="${rightW}" w:type="dxa"/><w:vAlign w:val="top"/></w:tcPr>${rightXml}</w:tc>
    </w:tr>
  </w:tbl>`;
}

function buildPortraitDocx(bodyInnerXml: string): ArrayBuffer {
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
        <w:color w:val="000000"/>
        <w:sz w:val="26"/>
        <w:szCs w:val="26"/>
      </w:rPr>
    </w:rPrDefault>
  </w:docDefaults>
</w:styles>`
  );

  // A4 dọc: 11906 x 16838 dxa, lề trái 1418 (~2.5cm), phải 1020 (~1.8cm), trên/dưới 1134 (~2.0cm) => rộng khả dụng 9468 dxa
  const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    ${bodyInnerXml}
    <w:sectPr>
      <w:pgSz w:w="11906" w:h="16838" w:orient="portrait"/>
      <w:pgMar w:top="1134" w:right="1020" w:bottom="1134" w:left="1418" w:header="600" w:footer="600" w:gutter="0"/>
    </w:sectPr>
  </w:body>
</w:document>`;

  zip.file('word/document.xml', documentXml);

  return zip.generate({
    type: 'arraybuffer',
    mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  }) as ArrayBuffer;
}

/** Bảng ngành, nghề kinh doanh 4 cột (tổng 9468 dxa) */
function buildBusinessLinesTable(): string {
  const cols = [620, 6288, 920, 1640]; // sum = 9468

  const headerRow = `<w:tr><w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>${[
    wCell(
      cols[0],
      wPara([{ text: 'STT', size: 24 }], { align: 'center', spaceBefore: 30, spaceAfter: 30, line: 230 })
    ),
    wCell(
      cols[1],
      wPara([{ text: 'Tên ngành', size: 24 }], { align: 'center', spaceBefore: 30, spaceAfter: 30, line: 230 })
    ),
    wCell(
      cols[2],
      wPara([{ text: 'Mã ngành', size: 24 }], { align: 'center', spaceBefore: 30, spaceAfter: 30, line: 230 })
    ),
    wCell(
      cols[3],
      wPara(
        [{ text: 'Ngành, nghề kinh doanh chính (đánh dấu X để chọn một trong các ngành, nghề đã kê khai)', size: 22 }],
        { align: 'center', spaceBefore: 30, spaceAfter: 30, line: 230 }
      )
    ),
  ].join('')}</w:tr>`;

  const nameCellXml = wPara(
    [
      { text: '{{ten_nganh}}', size: 24 },
      { text: '{#co_chi_tiet} - {{chi_tiet_dieu_le}}{/co_chi_tiet}', size: 24 },
    ],
    { align: 'left', spaceBefore: 25, spaceAfter: 25, line: 240 }
  );

  const dataRow = `<w:tr><w:trPr><w:cantSplit/></w:trPr>${[
    wCell(
      cols[0],
      wPara([{ text: '{#nganh_nghe}{{stt}}.', size: 24 }], { align: 'center', spaceBefore: 25, spaceAfter: 25, line: 240 })
    ),
    wCell(cols[1], nameCellXml),
    wCell(
      cols[2],
      wPara([{ text: '{{ma_nganh}}', size: 24 }], { align: 'center', spaceBefore: 25, spaceAfter: 25, line: 240 })
    ),
    wCell(
      cols[3],
      wPara([{ text: '{{dau_nganh_chinh}}{/nganh_nghe}', size: 24 }], { align: 'center', spaceBefore: 25, spaceAfter: 25, line: 240 })
    ),
  ].join('')}</w:tr>`;

  return buildBorderedTableXml(cols, [headerRow, dataRow]);
}

function buildIdTypeCheckboxesXml(): string {
  const tabRPr =
    '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:color w:val="000000"/><w:sz w:val="26"/><w:szCs w:val="26"/>';
  const tabRow = (leftRuns: RunOpt[], rightRuns: RunOpt[], spaceAfter = 20) => {
    const pPr = `<w:pPr><w:tabs><w:tab w:val="left" w:pos="4700"/></w:tabs><w:spacing w:before="20" w:after="${spaceAfter}" w:line="260" w:lineRule="auto"/><w:jc w:val="left"/></w:pPr>`;
    return `<w:p>${pPr}${leftRuns.map(wRun).join('')}<w:r><w:rPr>${tabRPr}</w:rPr><w:tab/></w:r>${rightRuns.map(wRun).join('')}</w:p>`;
  };
  return [
    wPara([{ text: 'Loại giấy tờ pháp lý của cá nhân:', size: 26 }], {
      align: 'left',
      spaceBefore: 30,
      spaceAfter: 25,
    }),
    tabRow(
      [{ text: '☐ Chứng minh nhân dân', size: 26 }],
      [{ text: '☑ Căn cước công dân', size: 26 }],
      20
    ),
    tabRow(
      [{ text: '☐ Hộ chiếu', size: 26 }],
      [
        { text: '☐ Loại khác ', size: 26 },
        { text: '(ghi rõ)', italic: true, size: 26 },
        { text: ': ................................', size: 26 },
      ],
      30
    ),
  ].join('');
}

function buildHeaderAndChapter1(): string {
  return [
    wPara([{ text: 'ĐIỀU LỆ', bold: true, size: 30 }], {
      align: 'center',
      spaceBefore: 0,
      spaceAfter: 60,
    }),
    wPara([{ text: '{{ten_cong_ty_hoa}}', bold: true, size: 28 }], {
      align: 'center',
      spaceBefore: 0,
      spaceAfter: 120,
    }),

    // Thông tin Chủ sở hữu Công ty TNHH 1TV
    wPara(
      [
        { text: 'Họ và tên chủ sở hữu ', size: 26 },
        { text: '(ghi bằng chữ in hoa)', italic: true, size: 26 },
        { text: ': {{csh1tv_ho_ten_hoa}}          Giới tính: {{csh1tv_gioi_tinh}}', size: 26 },
      ],
      { align: 'left', spaceBefore: 30, spaceAfter: 30 }
    ),
    wPara(
      [
        {
          text: 'Sinh ngày: {{csh1tv_ngay_sinh}}          Dân tộc: {{csh1tv_dan_toc}}          Quốc tịch: {{csh1tv_quoc_tich}}',
          size: 26,
        },
      ],
      { align: 'left', spaceBefore: 30, spaceAfter: 30 }
    ),
    buildIdTypeCheckboxesXml(),
    wPara(
      [
        {
          text: 'Số giấy tờ pháp lý của cá nhân: {{csh1tv_so_dinh_danh}}          Ngày cấp: {{csh1tv_ngay_cap}}',
          size: 26,
        },
      ],
      { align: 'left', spaceBefore: 30, spaceAfter: 30 }
    ),
    wPara([{ text: 'Nơi cấp: {{csh1tv_noi_cap}}', size: 26 }], {
      align: 'left',
      spaceBefore: 30,
      spaceAfter: 30,
    }),
    wPara(
      [
        { text: 'Ngày hết hạn ', size: 26 },
        { text: '(nếu có)', italic: true, size: 26 },
        { text: ':', size: 26 },
      ],
      { align: 'left', spaceBefore: 30, spaceAfter: 30 }
    ),
    wPara([{ text: 'Địa chỉ thường trú: {{csh1tv_dia_chi_thuong_tru}}', size: 26 }], {
      align: 'left',
      spaceBefore: 30,
      spaceAfter: 30,
    }),
    wPara([{ text: 'Địa chỉ liên lạc: {{csh1tv_dia_chi_lien_lac}}', size: 26 }], {
      align: 'left',
      spaceBefore: 30,
      spaceAfter: 50,
    }),
    wPara(
      [
        {
          text: 'Nay quyết định thành lập {{ten_cong_ty_hoa}} (dưới đây gọi tắt là Công ty) hoạt động tuân theo Luật Doanh nghiệp 2020 thông qua ngày 17/06/2020, Luật số 76/2025/QH15 sửa đổi, bổ sung một số điều của Luật Doanh nghiệp và các điều khoản sau đây của Bản điều lệ này:',
          size: 26,
        },
      ],
      { align: 'both', spaceBefore: 40, spaceAfter: 100, line: 264 }
    ),

    // CHƯƠNG I
    chapterHeading('Chương I', 'ĐIỀU KHOẢN CHUNG'),

    articleHeading('Điều 1. Phạm vi trách nhiệm:'),
    wPara(
      [
        {
          text: 'Chủ sở hữu Công ty chịu trách nhiệm đối với các khoản nợ và nghĩa vụ tài sản khác của Công ty trong giới hạn số vốn điều lệ của Công ty.',
          size: 26,
        },
      ],
      { align: 'both', spaceBefore: 25, spaceAfter: 50 }
    ),

    articleHeading('Điều 2. Tên doanh nghiệp'),
    wPara([{ text: '- Tên Công ty viết bằng Tiếng Việt: {{ten_cong_ty_hoa}}', size: 26 }], {
      align: 'left',
      spaceBefore: 25,
      spaceAfter: 25,
    }),
    wPara([{ text: '- Tên Công ty viết bằng tiếng nước ngoài: {{ten_nuoc_ngoai}}', size: 26 }], {
      align: 'left',
      spaceBefore: 25,
      spaceAfter: 25,
    }),
    wPara([{ text: '- Tên Công ty viết tắt: {{ten_viet_tat}}', size: 26 }], {
      align: 'left',
      spaceBefore: 25,
      spaceAfter: 50,
    }),

    articleHeading('Điều 3. Trụ sở chính và địa chỉ chi nhánh, văn phòng đại diện'),
    wPara([{ text: '- Trụ sở chính của Công ty đặt tại số: {{dia_chi_tru_so_day_du}}', size: 26 }], {
      align: 'both',
      spaceBefore: 25,
      spaceAfter: 40,
    }),
    bodyPara(
      'Chủ sở hữu có quyền quyết định thay đổi địa chỉ trụ sở chính của Công ty và thực hiện thủ tục đăng ký thay đổi với Cơ quan đăng ký kinh doanh theo đúng thời hạn quy định pháp luật.'
    ),

    wPara(
      [
        { text: 'Điều 4. ', bold: true, size: 26 },
        {
          text: 'Công ty có quyền thành lập chi nhánh, văn phòng đại diện và địa điểm kinh doanh ở trong nước hoặc nước ngoài để phục vụ mục tiêu hoạt động trong khuôn khổ pháp luật cho phép.',
          size: 26,
        },
      ],
      { align: 'both', spaceBefore: 80, spaceAfter: 60 }
    ),

    articleHeading('Điều 5. Ngành, nghề kinh doanh'),
    wPara([{ text: 'Phạm vi hoạt động: trong và ngoài nước', size: 26 }], {
      align: 'left',
      spaceBefore: 20,
      spaceAfter: 60,
    }),
    buildBusinessLinesTable(),

    articleHeading('Điều 6. Thời gian hoạt động'),
    bodyPara(
      '1. Thời gian hoạt động của Công ty là {{thoi_han_hoat_dong}} năm kể từ ngày được cấp Giấy chứng nhận đăng ký doanh nghiệp và hoạt động theo quy định pháp luật.'
    ),
    bodyPara(
      '2. Công ty có thể gia hạn hoặc kết thúc hoạt động trước thời hạn theo quyết định của Chủ sở hữu Công ty hoặc quy định pháp luật hiện hành.'
    ),

    articleHeading('Điều 7. Quy định về con dấu'),
    bodyPara(
      '1. Dấu của Công ty gồm dấu chế tác tại cơ sở khắc dấu hoặc dấu dưới dạng chữ ký số phù hợp pháp luật về giao dịch điện tử.'
    ),
    bodyPara('2. Công ty tự quyết định hình thức, số lượng và nội dung con dấu phù hợp quy định pháp luật; quy cách cơ bản của con dấu vật lý gồm:'),
    subPara('+ Hình tròn, kích thước đường kính vòng trong 24mm, vòng ngoài 36mm;'),
    subPara('+ Nội dung thể hiện tên Công ty, mã số doanh nghiệp và tên tỉnh/thành phố nơi đặt trụ sở chính;'),
    subPara('+ Mực đóng dấu màu đỏ.'),
    bodyPara('3. Công ty sử dụng 01 con dấu thống nhất (trừ khi Chủ sở hữu quyết định bổ sung theo nhu cầu hoạt động).'),
    bodyPara(
      '4. Công ty tự chịu trách nhiệm về tính hợp pháp, chính xác, không gây nhầm lẫn của mẫu dấu; mọi tranh chấp liên quan đến quản lý, lưu giữ, sử dụng con dấu được giải quyết tại Tòa án hoặc Trọng tài.'
    ),
    bodyPara('5. Người đại diện theo pháp luật của Công ty chịu trách nhiệm quản lý, lưu giữ và sử dụng con dấu.'),

    articleHeading('Điều 8. Người đại diện theo pháp luật'),
    wPara([{ text: '{#nguoi_dai_dien}', size: 26 }], { align: 'left', spaceBefore: 0, spaceAfter: 0 }),
    wPara([{ text: 'Ông (Bà): {{ho_ten_hoa}}          Giới tính: {{gioi_tinh}}', size: 26 }], {
      align: 'left',
      spaceBefore: 30,
      spaceAfter: 30,
    }),
    wPara(
      [
        {
          text: 'Sinh ngày: {{ngay_sinh}}          Dân tộc: {{dan_toc}}          Quốc tịch: {{quoc_tich}}',
          size: 26,
        },
      ],
      { align: 'left', spaceBefore: 30, spaceAfter: 30 }
    ),
    buildIdTypeCheckboxesXml(),
    wPara(
      [
        {
          text: 'Số giấy tờ pháp lý của cá nhân: {{so_dinh_danh}}          Ngày cấp: {{ngay_cap_giay_to}}',
          size: 26,
        },
      ],
      { align: 'left', spaceBefore: 30, spaceAfter: 30 }
    ),
    wPara([{ text: 'Nơi cấp: {{noi_cap_giay_to}}', size: 26 }], {
      align: 'left',
      spaceBefore: 30,
      spaceAfter: 30,
    }),
    wPara(
      [
        { text: 'Ngày hết hạn ', size: 26 },
        { text: '(nếu có)', italic: true, size: 26 },
        { text: ':', size: 26 },
      ],
      { align: 'left', spaceBefore: 30, spaceAfter: 30 }
    ),
    wPara([{ text: 'Địa chỉ thường trú: {{dia_chi_thuong_tru}}', size: 26 }], {
      align: 'left',
      spaceBefore: 30,
      spaceAfter: 30,
    }),
    wPara([{ text: 'Địa chỉ liên lạc: {{dia_chi_lien_lac}}', size: 26 }], {
      align: 'left',
      spaceBefore: 30,
      spaceAfter: 30,
    }),
    wPara([{ text: 'Chức danh: {{chuc_danh}}', size: 26 }], {
      align: 'left',
      spaceBefore: 30,
      spaceAfter: 60,
    }),
    wPara([{ text: '{/nguoi_dai_dien}', size: 26 }], { align: 'left', spaceBefore: 0, spaceAfter: 0 }),
  ].join('');
}

function buildChapter2AndChapter3(): string {
  return [
    chapterHeading('Chương II', 'VỐN VÀ CHỦ SỞ HỮU CÔNG TY'),

    articleHeading('Điều 9. Vốn điều lệ'),
    bodyPara('1. Toàn bộ vốn điều lệ của Công ty do Chủ sở hữu Công ty cam kết và đóng góp.'),
    wPara([{ text: '2. Vốn điều lệ của Công ty là: {{von_dieu_le|number}} vnđ', size: 26 }], {
      align: 'left',
      spaceBefore: 30,
      spaceAfter: 25,
    }),
    wPara([{ text: '    (Bằng chữ: {{von_dieu_le_chu}})', italic: true, size: 26 }], {
      align: 'left',
      spaceBefore: 10,
      spaceAfter: 25,
    }),
    wPara([{ text: '    bao gồm: - Tiền Việt Nam: {{von_dieu_le|number}} vnđ', size: 26 }], {
      align: 'left',
      spaceBefore: 15,
      spaceAfter: 40,
    }),
    bodyPara(
      '3. Thời điểm góp vốn: Chủ sở hữu góp đủ và đúng loại tài sản đã cam kết trong vòng 90 ngày kể từ ngày được cấp Giấy chứng nhận đăng ký doanh nghiệp (không tính thời gian vận chuyển, nhập khẩu tài sản góp vốn hoặc thủ tục chuyển quyền sở hữu tài sản).'
    ),

    articleHeading('Điều 10. Tăng, giảm vốn điều lệ'),
    bodyPara(
      '1. Công ty tăng vốn điều lệ khi Chủ sở hữu góp thêm vốn hoặc huy động thêm vốn góp từ cá nhân, tổ chức khác theo quyết định của Chủ sở hữu.'
    ),
    bodyPara(
      '2. Nếu tăng vốn bằng cách tiếp nhận thêm thành viên góp vốn mới, Công ty phải chuyển đổi loại hình sang Công ty TNHH hai thành viên trở lên (đăng ký thay đổi trong 10 ngày kể từ ngày hoàn tất tăng vốn) hoặc chuyển đổi sang Công ty cổ phần theo quy định Luật Doanh nghiệp.'
    ),
    bodyPara('3. Công ty được giảm vốn điều lệ trong hai trường hợp:'),
    subPara('a) Hoàn trả một phần vốn góp cho Chủ sở hữu khi Công ty đã hoạt động liên tục từ 02 năm trở lên kể từ ngày đăng ký thành lập và bảo đảm thanh toán đủ các khoản nợ, nghĩa vụ tài sản sau hoàn trả;'),
    subPara('b) Chủ sở hữu không thanh toán đủ và đúng hạn số vốn điều lệ đã cam kết theo khoản 3 Điều 9 Điều lệ này.'),

    articleHeading('Điều 11. Quyền của chủ sở hữu công ty'),
    bodyPara('1. Quyết định ban hành, sửa đổi, bổ sung nội dung Điều lệ Công ty.'),
    bodyPara('2. Quyết định chiến lược đầu tư, kế hoạch kinh doanh và cơ chế quản trị nội bộ.'),
    bodyPara('3. Quyết định tăng vốn điều lệ, chuyển nhượng một phần hoặc toàn bộ vốn điều lệ và phát hành trái phiếu.'),
    bodyPara('4. Quyết định phân bổ, sử dụng lợi nhuận sau khi hoàn thành nghĩa vụ thuế và tài chính.'),
    bodyPara('5. Quyết định tổ chức lại, giải thể hoặc yêu cầu phá sản Công ty.'),
    bodyPara('6. Thu hồi toàn bộ giá trị tài sản còn lại sau khi Công ty hoàn tất thủ tục giải thể hoặc phá sản.'),
    bodyPara('7. Thực hiện các quyền hợp pháp khác theo Luật Doanh nghiệp và Điều lệ này.'),

    articleHeading('Điều 12. Nghĩa vụ của Chủ sở hữu Công ty'),
    bodyPara('1. Góp đủ và đúng thời hạn số vốn điều lệ đã cam kết.'),
    bodyPara('2. Nghiêm chỉnh chấp hành Điều lệ Công ty.'),
    bodyPara('3. Tách bạch rõ tài sản, chi tiêu cá nhân và gia đình của Chủ sở hữu với tài sản và hoạt động chi tiêu của Công ty.'),
    bodyPara('4. Tuân thủ pháp luật về hợp đồng và quy định liên quan trong các giao dịch mua bán, vay, cho vay, cho thuê giữa Công ty và Chủ sở hữu.'),
    bodyPara('5. Chỉ rút vốn thông qua chuyển nhượng một phần hoặc toàn bộ vốn điều lệ; nếu rút vốn trái quy định phải liên đới cùng bên liên quan chịu trách nhiệm đối với các khoản nợ và nghĩa vụ tài sản của Công ty.'),
    bodyPara('6. Không được rút lợi nhuận khi Công ty chưa bảo đảm thanh toán đủ các khoản nợ và nghĩa vụ tài sản đến hạn.'),
    bodyPara('7. Thực hiện các nghĩa vụ khác theo Luật Doanh nghiệp và Điều lệ này.'),

    articleHeading('Điều 13. Thực hiện quyền của chủ sở hữu công ty trong một số trường hợp đặc biệt'),
    bodyPara('1. Khi chuyển nhượng, tặng cho một phần vốn điều lệ hoặc kết nạp thêm thành viên mới, Công ty phải tổ chức quản lý theo loại hình tương ứng và đăng ký thay đổi trong thời hạn 10 ngày kể từ ngày hoàn tất.'),
    bodyPara('2. Khi Chủ sở hữu bị tạm giam, chấp hành án phạt tù hoặc biện pháp xử lý hành chính bắt buộc thì ủy quyền cho người khác thực hiện một phần hoặc toàn bộ quyền, nghĩa vụ Chủ sở hữu.'),
    bodyPara('3. Nếu Chủ sở hữu qua đời, người thừa kế hợp pháp trở thành chủ sở hữu và Công ty thực hiện đăng ký thay đổi trong 10 ngày sau khi giải quyết xong thừa kế; trường hợp không có người thừa kế hoặc từ chối/bị truất quyền thừa kế thì xử lý theo Bộ luật Dân sự.'),
    bodyPara('4. Khi Chủ sở hữu bị tuyên bố mất tích, phần vốn góp được giải quyết theo pháp luật dân sự.'),
    bodyPara('5. Khi Chủ sở hữu bị mất, hạn chế năng lực hành vi dân sự hoặc khó khăn nhận thức, quyền và nghĩa vụ được thực hiện thông qua người đại diện hợp pháp.'),
    bodyPara('6. Khi Chủ sở hữu bị Tòa án cấm đảm nhiệm chức vụ hoặc hành nghề nhất định thì không được thực hiện công việc đó tại Công ty.'),

    chapterHeading('Chương III', 'CƠ CẤU TỔ CHỨC QUẢN LÝ CÔNG TY'),

    articleHeading('Điều 14. Cơ cấu tổ chức quản lý'),
    wPara([{ text: '- Chủ tịch Công ty: {{csh1tv_ho_ten_hoa}}', size: 26 }], {
      align: 'left',
      spaceBefore: 30,
      spaceAfter: 30,
    }),
    wPara([{ text: '- Giám đốc (Hoặc Tổng Giám đốc): {{ndd_ho_ten_hoa}}', size: 26 }], {
      align: 'left',
      spaceBefore: 30,
      spaceAfter: 60,
    }),

    articleHeading('Điều 15. Chủ tịch công ty'),
    bodyPara('1. Chủ sở hữu Công ty đồng thời là Chủ tịch Công ty; nhân danh Chủ sở hữu và Công ty thực hiện các quyền, nghĩa vụ thuộc thẩm quyền (trừ thẩm quyền của Giám đốc) và chịu trách nhiệm trước pháp luật cùng Chủ sở hữu.'),
    bodyPara('2. Quyền, nghĩa vụ và chế độ làm việc của Chủ tịch Công ty tuân thủ Điều lệ này, Luật Doanh nghiệp và quy định pháp luật liên quan.'),
    bodyPara('3. Quyết định của Chủ tịch Công ty về việc thực hiện quyền, nghĩa vụ của Chủ sở hữu có hiệu lực kể từ ngày được Chủ sở hữu phê duyệt.'),

    articleHeading('Điều 16. Giám đốc'),
    bodyPara('1. Chủ tịch Công ty bổ nhiệm hoặc thuê Giám đốc với nhiệm kỳ không quá 05 năm để điều hành hoạt động kinh doanh hằng ngày; Chủ tịch Công ty có thể kiêm nhiệm Giám đốc nếu pháp luật không hạn chế.'),
    bodyPara('2. Giám đốc tổ chức triển khai nghị quyết, quyết định của Chủ tịch Công ty; quyết định công việc điều hành hằng ngày; thực hiện kế hoạch kinh doanh, phương án đầu tư; ban hành quy chế nội bộ; bổ nhiệm, miễn nhiệm chức danh quản lý không thuộc thẩm quyền Chủ tịch Công ty; ký hợp đồng nhân danh Công ty; đề xuất cơ cấu tổ chức, phương án phân bổ lợi nhuận hoặc xử lý lỗ; trình báo cáo tài chính hằng năm; tuyển dụng lao động và thực hiện quyền, nghĩa vụ khác theo Điều lệ và hợp đồng lao động.'),
    bodyPara('3. Giám đốc phải đáp ứng điều kiện không thuộc đối tượng bị cấm thành lập, quản lý doanh nghiệp theo Luật Doanh nghiệp và có trình độ chuyên môn, kinh nghiệm quản trị phù hợp.'),

    articleHeading('Điều 17. Nghĩa vụ của Chủ tịch công ty, Giám đốc và người quản lý khác'),
    bodyPara('1. Chấp hành pháp luật, Điều lệ và quyết định hợp pháp của Chủ sở hữu Công ty.'),
    bodyPara('2. Thực thi nhiệm vụ trung thực, cẩn trọng, tận tâm nhằm bảo vệ tối đa lợi ích hợp pháp của Công ty và Chủ sở hữu.'),
    bodyPara('3. Trung thành với lợi ích Công ty; không lợi dụng chức vụ, thông tin, bí quyết, cơ hội kinh doanh hoặc tài sản Công ty để tư lợi hay phục vụ lợi ích bên thứ ba.'),
    bodyPara('4. Kê khai đầy đủ, kịp thời và lưu tại trụ sở chính thông tin các doanh nghiệp mà bản thân hoặc người có liên quan làm chủ hoặc nắm giữ cổ phần, phần vốn góp chi phối.'),
    bodyPara('5. Thực hiện các trách nhiệm khác theo Luật Doanh nghiệp và Điều lệ này.'),

    articleHeading('Điều 18. Thù lao, tiền lương và lợi ích khác của người quản lý công ty'),
    bodyPara('1. Người quản lý được hưởng tiền lương, thù lao, thưởng và quyền lợi căn cứ kết quả, hiệu quả kinh doanh của Công ty.'),
    bodyPara('2. Các khoản tiền lương, thù lao, thưởng nêu trên được tính vào chi phí kinh doanh theo pháp luật thuế thu nhập doanh nghiệp và trình bày thành mục riêng trong báo cáo tài chính hằng năm.'),
  ].join('');
}

function buildChapters4To6AndSignature(): string {
  const sigRightXml = [
    wPara([{ text: '{{noi_ky}}, {{ngay_ky|date}}', italic: true, size: 26 }], {
      align: 'center',
      spaceBefore: 120,
      spaceAfter: 80,
    }),
    wPara([{ text: 'Chủ Sở Hữu', bold: true, size: 26 }], {
      align: 'center',
      spaceBefore: 40,
      spaceAfter: 25,
    }),
    wPara([{ text: '(Ký tên)', italic: true, size: 24 }], {
      align: 'center',
      spaceBefore: 0,
      spaceAfter: 920,
    }),
    wPara([{ text: '{{csh1tv_ho_ten_hoa}}', bold: true, size: 26 }], {
      align: 'center',
      spaceBefore: 40,
      spaceAfter: 40,
    }),
  ].join('');

  const sigEmptyLeftXml = wPara([{ text: '', size: 26 }], {
    align: 'left',
    spaceBefore: 0,
    spaceAfter: 0,
  });

  return [
    chapterHeading('CHƯƠNG IV', 'KẾ TOÁN TÀI CHÍNH'),

    articleHeading('Điều 19. Năm tài chính'),
    bodyPara('1. Năm tài chính của Công ty tính từ ngày 01/01 đến hết ngày 31/12 dương lịch hằng năm.'),
    bodyPara('2. Năm tài chính đầu tiên bắt đầu từ ngày được cấp Giấy chứng nhận đăng ký doanh nghiệp đến hết ngày 31/12 của năm đó.'),

    articleHeading('Điều 20. Sổ sách kế toán – Báo cáo tài chính'),
    bodyPara('1. Công ty lập và lưu giữ đầy đủ hệ thống sổ sách kế toán theo đúng chế độ kế toán và pháp luật hiện hành.'),
    bodyPara('2. Kết thúc mỗi năm tài chính, Công ty lập báo cáo tài chính trình Chủ sở hữu xem xét, phê duyệt.'),
    bodyPara('3. Trong thời hạn 90 ngày kể từ ngày kết thúc năm tài chính, báo cáo tài chính năm được nộp tới Cơ quan thuế, Cơ quan đăng ký kinh doanh và Cơ quan thống kê có thẩm quyền theo quy định.'),

    chapterHeading('CHƯƠNG V', 'THÀNH LẬP, TỔ CHỨC LẠI, GIẢI THỂ'),

    articleHeading('Điều 21. Thành lập'),
    bodyPara('1. Công ty chính thức thành lập sau khi Điều lệ được Chủ sở hữu thông qua và Cơ quan đăng ký kinh doanh cấp Giấy chứng nhận đăng ký doanh nghiệp.'),
    bodyPara('2. Toàn bộ chi phí hợp lý liên quan quá trình thành lập được hạch toán vào chi phí của Công ty trong năm tài chính đầu tiên.'),

    articleHeading('Điều 22. Tổ chức lại'),
    bodyPara('Việc chia, tách, hợp nhất, sáp nhập hoặc chuyển đổi loại hình doanh nghiệp do Chủ sở hữu quyết định và tiến hành theo các Điều 198 đến Điều 202 của Luật Doanh nghiệp.'),

    articleHeading('Điều 23. Giải thể và thanh lý tài sản của công ty'),
    bodyPara('1. Công ty bị giải thể khi hết thời hạn hoạt động ghi trong Điều lệ mà không gia hạn; theo quyết định của Chủ sở hữu; hoặc bị thu hồi Giấy chứng nhận đăng ký doanh nghiệp theo luật định.'),
    bodyPara('2. Công ty chỉ được giải thể khi bảo đảm thanh toán hết mọi khoản nợ, nghĩa vụ tài sản và không đang trong quá trình giải quyết tranh chấp tại Tòa án hoặc Trọng tài.'),
    bodyPara('3. Trình tự giải thể và thủ tục thanh lý tài sản thực hiện đúng theo Điều 208 và Điều 209 của Luật Doanh nghiệp.'),

    chapterHeading('CHƯƠNG VI', 'ĐIỀU KHOẢN THI HÀNH'),

    articleHeading('Điều 24. Hiệu lực của Điều lệ'),
    bodyPara('Điều lệ này có hiệu lực thi hành kể từ ngày Chủ sở hữu ký ban hành và Công ty được cấp Giấy chứng nhận đăng ký doanh nghiệp.'),

    articleHeading('Điều 25. Điều khoản cuối cùng'),
    bodyPara('1. Các vấn đề chưa được quy định tại Điều lệ này được điều chỉnh bởi Luật Doanh nghiệp và văn bản pháp luật liên quan.'),
    bodyPara('2. Nếu điều khoản nào của Điều lệ mâu thuẫn với quy định pháp luật hiện hành thì áp dụng theo pháp luật và Chủ sở hữu sẽ xem xét sửa đổi kịp thời.'),
    bodyPara('3. Mọi sửa đổi, bổ sung Điều lệ do Chủ sở hữu Công ty quyết định bằng văn bản.'),
    bodyPara('Bản Điều lệ này đã được Chủ sở hữu Công ty rà soát từng chương, từng điều và ký tên xác nhận.'),
    bodyPara('Bản Điều lệ này gồm VI chương 25 điều, được lập thành 02 bản có giá trị pháp lý như nhau: 01 bản đăng ký tại Cơ quan đăng ký kinh doanh và 01 bản lưu trữ tại trụ sở chính của Công ty.'),

    buildBorderlessTwoColXml(sigEmptyLeftXml, sigRightXml, 4300, 5168),
  ].join('');
}

/**
 * Sinh file Word mẫu (.docx) hoàn chỉnh cho Điều lệ Công ty TNHH 1 thành viên
 */
export function buildDieuLeTnhh1tvDocxBuffer(): ArrayBuffer {
  const bodyXml = [
    buildHeaderAndChapter1(),
    buildChapter2AndChapter3(),
    buildChapters4To6AndSignature(),
  ].join('');

  return buildPortraitDocx(bodyXml);
}

export const DIEU_LE_TNHH_1TV_TEMPLATE_ID = 'tpl_stc_dieu_le_tnhh_1tv';

/**
 * Đóng gói đầy đủ bản ghi BieuMauWord cho Điều lệ Công ty TNHH 1TV để lưu lên kho Cloud (Hồ sơ Sở Tài chính)
 */
export function createDieuLeTnhh1tvTemplate(): BieuMauWord {
  const buffer = buildDieuLeTnhh1tvDocxBuffer();
  const inspected = inspectDocxTemplate(buffer);

  return {
    id: DIEU_LE_TNHH_1TV_TEMPLATE_ID,
    ten_bieu_mau: 'Điều lệ Công ty trách nhiệm hữu hạn một thành viên',
    the_loai: 'SO_TAI_CHINH',
    nhom: 'DIEU_LE',
    hau_to_file: 'DieuLeCongTyTNHH1TV',
    ap_dung_loai_hinh: ['TNHH_1TV'],
    ap_dung_nghiep_vu: ['THANH_LAP_MOI', 'THAY_DOI_NOI_DUNG'],
    can_cu_phap_ly: 'Luật Doanh nghiệp 2020 & Luật số 76/2025/QH15 (VI Chương, 25 Điều)',
    phien_ban: 'v1.0',
    ngay_ap_dung: new Date().toISOString().slice(0, 10),
    trang_thai: 'HIEU_LUC',
    la_mau_mac_dinh: false,
    nguon_luu: 'CLOUD',
    ten_file_goc: 'Dieu_le_Cong_ty_TNHH_1TV.docx',
    kich_thuoc_bytes: buffer.byteLength,
    ngay_tai_len: new Date().toISOString(),
    truong_phat_hien: inspected.truong_phat_hien,
    vong_lap_phat_hien: inspected.vong_lap_phat_hien,
    file_data: buffer,
  };
}

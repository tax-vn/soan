/**
 * Trình tạo file Word mẫu (.docx) chuẩn OOXML khổ A4 dọc (Portrait)
 * cho MẪU SỐ 2 — GIẤY ĐỀ NGHỊ ĐĂNG KÝ DOANH NGHIỆP (CÔNG TY TRÁCH NHIỆM HỮU HẠN MỘT THÀNH VIÊN)
 * (Ban hành kèm Thông tư 68/2025/TT-BTC, Nghị định 168/2025/NĐ-CP & Nghị định 296/2026/NĐ-CP — Nhóm Hồ sơ Sở Tài chính).
 *
 * Cấu trúc đầy đủ theo biểu mẫu chuẩn 12 mục + Phụ lục Cam kết NĐT nước ngoài (khi có vốn ngoại):
 *  - Phần đầu: Quốc hiệu, Tiêu ngữ, thông tin người đăng ký (NĐDPL / Chủ tịch công ty / Chủ tịch HĐTV) & khung dự phòng.
 *  - Mục 1: Tình trạng thành lập (7 lựa chọn căn thẳng cột dọc) & các khung chuyển đổi / loại hình đặc thù.
 *  - Mục 2: Tên công ty (Tiếng Việt, tiếng nước ngoài, viết tắt).
 *  - Mục 3: Địa chỉ trụ sở chính (2 cấp), KCN/KCX/KKT/KCNC & đất đảo/biên giới/ven biển.
 *  - Mục 4: Bảng Ngành, nghề kinh doanh 4 cột (lặp tự động {#nganh_nghe}, ghép chi tiết).
 *  - Mục 5: Chủ sở hữu — 5a) Cá nhân (tự điền khi CSH là cá nhân) & 5b) Tổ chức + bảng 13 cột NĐDPL/NĐDUQ (CCCD 1 hàng) + Mô hình tổ chức.
 *  - Mục 6: Vốn điều lệ & tùy chọn hiển thị giá trị ngoại tệ.
 *  - Mục 7: Bảng Nguồn vốn điều lệ 3 cột (Ngân sách, Tư nhân, Nước ngoài, Khác, Tổng cộng).
 *  - Mục 8: Bảng Tài sản góp vốn 4 cột (6 nhóm tài sản + Tổng số).
 *  - Mục 9: Người đại diện theo pháp luật (hỗ trợ lặp nhiều NĐDPL {#nguoi_dai_dien} + khung dự phòng).
 *  - Mục 10: Bảng Thông tin đăng ký thuế 2 cột (chỉ tiêu 10.1 đến 10.9, mọi ô tích chọn căn thẳng cột dọc).
 *  - Mục 11: Phương thức đóng BHXH (căn thẳng 3 cột tab stop).
 *  - Mục 12: Thông tin về chủ sở hữu hưởng lợi, cam kết & khối ký tên + Phụ lục Cam kết NĐT nước ngoài (nếu có).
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
  superscript?: boolean;
  size?: number; // half-points (16 = 8pt, 22 = 11pt, 24 = 12pt, 26 = 13pt, 28 = 14pt)
}

function wRun(opt: RunOpt): string {
  const sz = opt.size ?? 26;
  const rPr = [
    '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/>',
    opt.bold ? '<w:b/>' : '',
    opt.italic ? '<w:i/>' : '',
    opt.underline ? '<w:u w:val="single"/>' : '',
    opt.superscript ? '<w:vertAlign w:val="superscript"/>' : '',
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
  pageBreakBefore?: boolean;
}

function wPara(runs: Array<string | RunOpt>, opts?: ParaOpt): string {
  const align = opts?.align ?? 'left';
  const before = opts?.spaceBefore ?? 40;
  const after = opts?.spaceAfter ?? 40;
  const line = opts?.line ?? 255;
  const indParts: string[] = [];
  if (opts?.leftIndent) indParts.push(`w:left="${opts.leftIndent}"`);
  if (opts?.firstLine) indParts.push(`w:firstLine="${opts.firstLine}"`);
  const indXml = indParts.length > 0 ? `<w:ind ${indParts.join(' ')}/>` : '';
  const keepXml = opts?.keepNext ? '<w:keepNext/>' : '';
  const pbXml = opts?.pageBreakBefore ? '<w:pageBreakBefore/>' : '';
  const pPr = `<w:pPr>${keepXml}${pbXml}<w:spacing w:before="${before}" w:after="${after}" w:line="${line}" w:lineRule="auto"/>${indXml}<w:jc w:val="${align}"/></w:pPr>`;
  const inner = runs
    .map((r) => (typeof r === 'string' ? wRun({ text: r }) : wRun(r)))
    .join('');
  return `<w:p>${pPr}${inner}</w:p>`;
}

/** Đoạn văn nhiều cột căn thẳng hàng bằng tab stop (chuẩn cho Word, Xem trước A4 & In PDF) */
function wTabRowPara(
  segments: Array<string | Array<string | RunOpt>>,
  tabStopsDxa: number[],
  opts?: { size?: number; spaceBefore?: number; spaceAfter?: number; line?: number }
): string {
  const sz = opts?.size ?? 24;
  const before = opts?.spaceBefore ?? 20;
  const after = opts?.spaceAfter ?? 20;
  const line = opts?.line ?? 245;
  const tabRPr = `<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:color w:val="000000"/><w:sz w:val="${sz}"/><w:szCs w:val="${sz}"/>`;
  const tabsXml = tabStopsDxa.map((pos) => `<w:tab w:val="left" w:pos="${pos}"/>`).join('');
  const pPr = `<w:pPr><w:tabs>${tabsXml}</w:tabs><w:spacing w:before="${before}" w:after="${after}" w:line="${line}" w:lineRule="auto"/><w:jc w:val="left"/></w:pPr>`;
  const inner = segments
    .map((seg, idx) => {
      const segRuns = Array.isArray(seg) ? seg : [{ text: seg, size: sz }];
      const segXml = segRuns
        .map((r) => (typeof r === 'string' ? wRun({ text: r, size: sz }) : wRun({ size: sz, ...r })))
        .join('');
      return (idx > 0 ? `<w:r><w:rPr>${tabRPr}</w:rPr><w:tab/></w:r>` : '') + segXml;
    })
    .join('');
  return `<w:p>${pPr}${inner}</w:p>`;
}

/** Đoạn văn 1 dòng gồm nhãn bên trái và ô checkbox căn thẳng cột dọc bằng tab stop */
function wTabCheckboxPara(
  label: string,
  box: string,
  tabPosDxa = 5600,
  size = 24,
  spaceAfter = 20
): string {
  return wTabRowPara([label, box], [tabPosDxa], { size, spaceBefore: 20, spaceAfter, line: 245 });
}

interface CellSpec {
  width: number;
  gridSpan?: number;
  vMerge?: 'restart' | 'continue';
  vAlign?: 'top' | 'center' | 'bottom';
  noWrap?: boolean;
  contentXml?: string;
}

function wCell(spec: CellSpec): string {
  const tcPrParts: string[] = [
    `<w:tcW w:w="${spec.width}" w:type="dxa"/>`,
    spec.gridSpan && spec.gridSpan > 1 ? `<w:gridSpan w:val="${spec.gridSpan}"/>` : '',
    spec.vMerge === 'restart'
      ? '<w:vMerge w:val="restart"/>'
      : spec.vMerge === 'continue'
      ? '<w:vMerge/>'
      : '',
    spec.noWrap ? '<w:noWrap/>' : '',
    `<w:vAlign w:val="${spec.vAlign ?? 'center'}"/>`,
  ];
  const inner =
    spec.contentXml ?? '<w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr></w:p>';
  return `<w:tc><w:tcPr>${tcPrParts.join('')}</w:tcPr>${inner}</w:tc>`;
}

function buildTableXml(
  colWidths: number[],
  rowsXml: string[],
  opts?: { bordered?: boolean; cellPadLR?: number; cellPadTB?: number }
): string {
  const totalWidth = colWidths.reduce((sum, w) => sum + w, 0);
  const bordered = opts?.bordered ?? true;
  const padLR = opts?.cellPadLR ?? (bordered ? 75 : 20);
  const padTB = opts?.cellPadTB ?? (bordered ? 55 : 20);
  const tblGrid = `<w:tblGrid>${colWidths.map((w) => `<w:gridCol w:w="${w}"/>`).join('')}</w:tblGrid>`;
  const bordersXml = bordered
    ? `<w:tblBorders>
        <w:top w:val="single" w:sz="6" w:space="0" w:color="000000"/>
        <w:left w:val="single" w:sz="6" w:space="0" w:color="000000"/>
        <w:bottom w:val="single" w:sz="6" w:space="0" w:color="000000"/>
        <w:right w:val="single" w:sz="6" w:space="0" w:color="000000"/>
        <w:insideH w:val="single" w:sz="4" w:space="0" w:color="000000"/>
        <w:insideV w:val="single" w:sz="4" w:space="0" w:color="000000"/>
      </w:tblBorders>`
    : `<w:tblBorders>
        <w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>
        <w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>
        <w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>
        <w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>
        <w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>
        <w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>
      </w:tblBorders>`;

  return `<w:tbl>
    <w:tblPr>
      <w:tblW w:w="${totalWidth}" w:type="dxa"/>
      <w:jc w:val="center"/>
      ${bordersXml}
      <w:tblCellMar>
        <w:top w:w="${padTB}" w:type="dxa"/>
        <w:left w:w="${padLR}" w:type="dxa"/>
        <w:bottom w:w="${padTB}" w:type="dxa"/>
        <w:right w:w="${padLR}" w:type="dxa"/>
      </w:tblCellMar>
      <w:tblLayout w:type="fixed"/>
    </w:tblPr>
    ${tblGrid}
    ${rowsXml.join('')}
  </w:tbl>`;
}

/** Khung viền 1 ô (hộp dự phòng thông tin cá nhân & HKD chuyển đổi) */
function buildBoxedPanel(paragraphsXml: string[], width = 9468): string {
  const row = `<w:tr><w:trPr><w:cantSplit/></w:trPr>${wCell({
    width,
    vAlign: 'top',
    contentXml: paragraphsXml.join(''),
  })}</w:tr>`;
  return buildTableXml([width], [row], { bordered: true, cellPadLR: 100, cellPadTB: 65 });
}

/** Danh sách tùy chọn có ô tích chọn căn thẳng cột dọc bên phải */
function buildCheckboxListTable(
  items: Array<{ label: string | Array<string | RunOpt>; box: string }>,
  totalWidth = 9468,
  fontSize = 26
): string {
  const boxW = 700;
  const labelW = totalWidth - boxW;
  const rows = items.map((it) => {
    const labelRuns = Array.isArray(it.label)
      ? it.label.map((r) => (typeof r === 'string' ? { text: r, size: fontSize } : { size: fontSize, ...r }))
      : [{ text: it.label, size: fontSize }];
    return `<w:tr><w:trPr><w:cantSplit/></w:trPr>${wCell({
      width: labelW,
      vAlign: 'center',
      contentXml: wPara(labelRuns, {
        align: 'left',
        spaceBefore: 22,
        spaceAfter: 22,
        line: 245,
      }),
    })}${wCell({
      width: boxW,
      vAlign: 'center',
      noWrap: true,
      contentXml: wPara([{ text: it.box, size: fontSize }], {
        align: 'center',
        spaceBefore: 22,
        spaceAfter: 22,
        line: 245,
      }),
    })}</w:tr>`;
  });
  return buildTableXml([labelW, boxW], rows, { bordered: false, cellPadLR: 20, cellPadTB: 8 });
}

/** Khung dự phòng thông tin cá nhân (dùng cho Người đăng ký, CSH cá nhân và NĐDPL) */
function buildPersonBackupBox(tags: {
  danToc: string;
  quocTich: string;
  ngayCap: string;
  noiCap: string;
  soNhaTt: string;
  xaPhuongTt: string;
  tinhThanhTt: string;
  quocGiaTt: string;
}): string {
  return buildBoxedPanel([
    wTabRowPara(
      [`Dân tộc: ${tags.danToc}`, `Quốc tịch: ${tags.quocTich}`],
      [4200],
      { size: 24, spaceBefore: 20, spaceAfter: 30 }
    ),
    wPara(
      [
        { text: 'Số Hộ chiếu (', size: 24 },
        { text: 'đối với cá nhân Việt Nam không có số định danh cá nhân', italic: true, size: 24 },
        { text: ')/Số Hộ chiếu nước ngoài hoặc giấy tờ có giá trị thay thế hộ chiếu nước ngoài (', size: 24 },
        { text: 'đối với cá nhân là người nước ngoài', italic: true, size: 24 },
        { text: '): ............................', size: 24 },
      ],
      { align: 'both', spaceBefore: 20, spaceAfter: 30, line: 245 }
    ),
    wTabRowPara(
      [`Ngày cấp: ${tags.ngayCap}`, `Nơi cấp: ${tags.noiCap}`],
      [3300],
      { size: 24, spaceBefore: 20, spaceAfter: 30 }
    ),
    wPara([{ text: 'Nơi thường trú:', size: 24 }], { spaceBefore: 20, spaceAfter: 20 }),
    wPara(
      [
        {
          text: `Số nhà/phòng, ngách/hẻm, ngõ/kiệt, đường/phố/đại lộ, tổ/xóm/ấp/thôn: ${tags.soNhaTt}`,
          size: 24,
        },
      ],
      { spaceBefore: 15, spaceAfter: 25, line: 245 }
    ),
    wPara([{ text: `Xã/Phường/Đặc khu: ${tags.xaPhuongTt}`, size: 24 }], {
      spaceBefore: 15,
      spaceAfter: 25,
      line: 245,
    }),
    wPara([{ text: `Tỉnh/Thành phố trực thuộc trung ương: ${tags.tinhThanhTt}`, size: 24 }], {
      spaceBefore: 15,
      spaceAfter: 25,
      line: 245,
    }),
    wPara([{ text: `Quốc gia: ${tags.quocGiaTt}`, size: 24 }], {
      spaceBefore: 15,
      spaceAfter: 15,
      line: 245,
    }),
  ]);
}

function buildPortraitDocxWithPageNumbers(bodyInnerXml: string): ArrayBuffer {
  const zip = new PizZip();

  zip.file(
    '[Content_Types].xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
  <Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>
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
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>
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

  zip.file(
    'word/footer1.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:p>
    <w:pPr><w:jc w:val="right"/></w:pPr>
    <w:fldSimple w:instr="PAGE">
      <w:r>
        <w:rPr>
          <w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/>
          <w:sz w:val="22"/><w:szCs w:val="22"/>
        </w:rPr>
        <w:t>1</w:t>
      </w:r>
    </w:fldSimple>
  </w:p>
</w:ftr>`
  );

  // Khổ A4 dọc: 210mm x 297mm (11906 x 16838 dxa), lề trái 2.5cm (1418), phải 1.8cm (1020), trên/dưới 2.0cm (1134)
  // Chiều rộng khả dụng: 9468 dxa
  const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body>
    ${bodyInnerXml}
    <w:sectPr>
      <w:footerReference w:type="default" r:id="rId2"/>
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

/** Mục 4: Bảng Ngành, nghề kinh doanh 4 cột (tổng 9468 dxa) */
function buildBusinessLinesTable(): string {
  const cols = [620, 5600, 1180, 2068]; // sum = 9468
  const headerRow = `<w:tr><w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>${[
    wCell({
      width: cols[0],
      noWrap: true,
      contentXml: wPara([{ text: 'STT', bold: true, size: 24 }], {
        align: 'center',
        spaceBefore: 35,
        spaceAfter: 35,
        line: 230,
      }),
    }),
    wCell({
      width: cols[1],
      contentXml: wPara([{ text: 'Tên ngành', bold: true, size: 24 }], {
        align: 'center',
        spaceBefore: 35,
        spaceAfter: 35,
        line: 230,
      }),
    }),
    wCell({
      width: cols[2],
      contentXml: wPara([{ text: 'Mã ngành', bold: true, size: 24 }], {
        align: 'center',
        spaceBefore: 35,
        spaceAfter: 35,
        line: 230,
      }),
    }),
    wCell({
      width: cols[3],
      contentXml: wPara(
        [
          { text: 'Ngành, nghề kinh doanh chính ', bold: true, size: 23 },
          {
            text: '(đánh dấu X để chọn một trong các ngành, nghề đã kê khai)',
            bold: true,
            italic: true,
            size: 23,
          },
        ],
        { align: 'center', spaceBefore: 35, spaceAfter: 35, line: 230 }
      ),
    }),
  ].join('')}</w:tr>`;

  const dataRow = `<w:tr><w:trPr><w:cantSplit/></w:trPr>${[
    wCell({
      width: cols[0],
      vAlign: 'top',
      noWrap: true,
      contentXml: wPara([{ text: '{#nganh_nghe}{{stt}}', size: 23 }], {
        align: 'center',
        spaceBefore: 30,
        spaceAfter: 30,
        line: 230,
      }),
    }),
    wCell({
      width: cols[1],
      vAlign: 'top',
      contentXml: [
        wPara([{ text: '{{ten_nganh}}', size: 23 }], {
          align: 'left',
          spaceBefore: 30,
          spaceAfter: 15,
          line: 230,
        }),
        wPara([{ text: '{#co_chi_tiet}{{chi_tiet_dieu_le}}{/co_chi_tiet}', italic: true, size: 22 }], {
          align: 'left',
          spaceBefore: 0,
          spaceAfter: 25,
          line: 225,
        }),
      ].join(''),
    }),
    wCell({
      width: cols[2],
      vAlign: 'center',
      noWrap: true,
      contentXml: wPara([{ text: '{{ma_nganh}}', size: 23 }], {
        align: 'center',
        spaceBefore: 30,
        spaceAfter: 30,
        line: 230,
      }),
    }),
    wCell({
      width: cols[3],
      vAlign: 'center',
      contentXml: wPara([{ text: '{{dau_nganh_chinh}}{/nganh_nghe}', bold: true, size: 23 }], {
        align: 'center',
        spaceBefore: 30,
        spaceAfter: 30,
        line: 230,
      }),
    }),
  ].join('')}</w:tr>`;

  return buildTableXml(cols, [headerRow, dataRow], { bordered: true, cellPadLR: 60, cellPadTB: 45 });
}

/** Mục 5b: Bảng 13 cột NĐDPL / NĐDUQ của chủ sở hữu là tổ chức (tổng 9468 dxa, CCCD 1 hàng) */
function buildOrgOwnerRepsTable(): string {
  // 13 cột tổng đúng 9468 dxa:
  // 1:STT(340), 2:Tên(1050), 3:Ngày sinh(740), 4:GT(380), 5:Giấy tờ/CCCD(1260 - đủ rộng cho 12 số 1 hàng!),
  // 6:QT(520), 7:DT(440), 8:Địa chỉ(1050), 9:Vốn đại diện(840), 10:Tỷ lệ(430), 11:Thời điểm(670), 12:Chữ ký(948), 13:Ghi chú(800)
  const cols = [340, 1050, 740, 380, 1260, 520, 440, 1050, 840, 430, 670, 948, 800];
  const hCell = (
    w: number,
    content: string | Array<string | RunOpt>,
    opts?: { vMerge?: 'restart' | 'continue'; gridSpan?: number; italic?: boolean }
  ) => {
    const runs = Array.isArray(content)
      ? content.map((r) =>
          typeof r === 'string' ? { text: r, bold: true, italic: opts?.italic, size: 16 } : { bold: true, size: 16, ...r }
        )
      : [{ text: content, bold: true, italic: opts?.italic, size: 16 }];
    return wCell({
      width: w,
      vMerge: opts?.vMerge,
      gridSpan: opts?.gridSpan,
      contentXml: wPara(runs, {
        align: 'center',
        spaceBefore: 20,
        spaceAfter: 20,
        line: 200,
      }),
    });
  };

  const rowHeader1 = `<w:tr><w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>${[
    hCell(cols[0], 'STT', { vMerge: 'restart' }),
    hCell(cols[1], 'Tên người đại diện theo pháp luật/người đại diện theo ủy quyền', { vMerge: 'restart' }),
    hCell(cols[2], 'Ngày, tháng, năm sinh', { vMerge: 'restart' }),
    hCell(cols[3], 'Giới tính', { vMerge: 'restart' }),
    hCell(
      cols[4],
      ['Số, ngày cấp, cơ quan cấp Giấy tờ pháp lý của cá nhân', { text: '5', superscript: true }],
      { vMerge: 'restart' }
    ),
    hCell(cols[5], 'Quốc tịch', { vMerge: 'restart' }),
    hCell(cols[6], 'Dân tộc', { vMerge: 'restart' }),
    hCell(cols[7], 'Địa chỉ liên lạc', { vMerge: 'restart' }),
    hCell(
      cols[8] + cols[9] + cols[10],
      ['Vốn được ủy quyền', { text: '6', superscript: true }],
      { gridSpan: 3 }
    ),
    hCell(
      cols[11],
      ['Chữ ký của người đại diện theo pháp luật/người đại diện theo ủy quyền', { text: '8', superscript: true }],
      { vMerge: 'restart' }
    ),
    hCell(cols[12], 'Ghi chú (nếu có)', { vMerge: 'restart' }),
  ].join('')}</w:tr>`;

  const rowHeader2 = `<w:tr><w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>${[
    wCell({ width: cols[0], vMerge: 'continue' }),
    wCell({ width: cols[1], vMerge: 'continue' }),
    wCell({ width: cols[2], vMerge: 'continue' }),
    wCell({ width: cols[3], vMerge: 'continue' }),
    wCell({ width: cols[4], vMerge: 'continue' }),
    wCell({ width: cols[5], vMerge: 'continue' }),
    wCell({ width: cols[6], vMerge: 'continue' }),
    wCell({ width: cols[7], vMerge: 'continue' }),
    hCell(cols[8], [
      'Tổng giá trị vốn được đại diện ',
      { text: '(bằng số; VNĐ và giá trị tương đương theo đơn vị tiền nước ngoài, nếu có)', italic: true },
    ]),
    hCell(cols[9], ['Tỷ lệ', { text: '7', superscript: true }, ' (%)']),
    hCell(cols[10], 'Thời điểm đại diện phần vốn'),
    wCell({ width: cols[11], vMerge: 'continue' }),
    wCell({ width: cols[12], vMerge: 'continue' }),
  ].join('')}</w:tr>`;

  const rowNums = `<w:tr><w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>${cols
    .map((w, i) =>
      wCell({
        width: w,
        noWrap: true,
        contentXml: wPara([{ text: String(i + 1), bold: true, size: 16 }], {
          align: 'center',
          spaceBefore: 15,
          spaceAfter: 15,
          line: 200,
        }),
      })
    )
    .join('')}</w:tr>`;

  const dataCell = (w: number, text: string, align: 'left' | 'center' | 'right' = 'center', noWrap = false) =>
    wCell({
      width: w,
      vAlign: 'top',
      noWrap,
      contentXml: wPara([{ text, size: 16 }], {
        align,
        spaceBefore: 25,
        spaceAfter: 25,
        line: 205,
      }),
    });

  const dataRow = `<w:tr><w:trPr><w:cantSplit/></w:trPr>${[
    dataCell(cols[0], '{#m2_tc_dai_dien}{{stt}}', 'center', true),
    dataCell(cols[1], '{{ho_ten_hoa}}', 'left'),
    dataCell(cols[2], '{{ngay_sinh}}', 'center', true),
    dataCell(cols[3], '{{gioi_tinh}}', 'center', true),
    wCell({
      width: cols[4],
      vAlign: 'top',
      noWrap: true,
      contentXml: [
        wPara([{ text: '{{so_dinh_danh}}', size: 16 }], {
          align: 'center',
          spaceBefore: 25,
          spaceAfter: 10,
          line: 200,
        }),
        wPara([{ text: '{{ngay_cap}}', size: 15 }], {
          align: 'center',
          spaceBefore: 0,
          spaceAfter: 10,
          line: 195,
        }),
        wPara([{ text: '{{noi_cap}}', size: 15 }], {
          align: 'center',
          spaceBefore: 0,
          spaceAfter: 20,
          line: 195,
        }),
      ].join(''),
    }),
    dataCell(cols[5], '{{quoc_tich}}', 'center'),
    dataCell(cols[6], '{{dan_toc}}', 'center'),
    dataCell(cols[7], '{{dia_chi_lien_lac}}', 'left'),
    dataCell(cols[8], '{{von_dai_dien}}', 'right'),
    dataCell(cols[9], '{{ty_le_dai_dien}}', 'center', true),
    dataCell(cols[10], '{{thoi_diem_dai_dien}}', 'center'),
    dataCell(cols[11], '', 'center'),
    dataCell(cols[12], '{{ghi_chu}}{/m2_tc_dai_dien}', 'left'),
  ].join('')}</w:tr>`;

  return buildTableXml(cols, [rowHeader1, rowHeader2, rowNums, dataRow], {
    bordered: true,
    cellPadLR: 30,
    cellPadTB: 30,
  });
}

/** Mục 7: Bảng Nguồn vốn điều lệ 3 cột (tổng 9468 dxa) */
function buildCapitalSourcesTable(): string {
  const cols = [3200, 4868, 1400]; // sum = 9468
  const headerRow = `<w:tr><w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>${[
    wCell({
      width: cols[0],
      contentXml: wPara([{ text: 'Loại nguồn vốn', bold: true, size: 24 }], {
        align: 'center',
        spaceBefore: 35,
        spaceAfter: 35,
        line: 230,
      }),
    }),
    wCell({
      width: cols[1],
      contentXml: wPara(
        [
          { text: 'Số tiền ', bold: true, size: 24 },
          {
            text: '(bằng số; VNĐ và giá trị tương đương theo đơn vị tiền nước ngoài, nếu có)',
            bold: true,
            italic: true,
            size: 23,
          },
        ],
        { align: 'center', spaceBefore: 35, spaceAfter: 35, line: 230 }
      ),
    }),
    wCell({
      width: cols[2],
      contentXml: wPara([{ text: 'Tỷ lệ (%)', bold: true, size: 24 }], {
        align: 'center',
        spaceBefore: 35,
        spaceAfter: 35,
        line: 230,
      }),
    }),
  ].join('')}</w:tr>`;

  const sourceRows: Array<{ label: string; valTag: string; pctTag: string; bold?: boolean }> = [
    { label: 'Vốn ngân sách nhà nước', valTag: '{{m2_von_ngan_sach}}', pctTag: '{{m2_ty_le_von_ns}}' },
    { label: 'Vốn tư nhân', valTag: '{{m2_von_tu_nhan}}', pctTag: '{{m2_ty_le_von_tn}}' },
    { label: 'Vốn nước ngoài', valTag: '{{m2_von_nuoc_ngoai}}', pctTag: '{{m2_ty_le_von_nn}}' },
    { label: 'Vốn khác', valTag: '{{m2_von_khac}}', pctTag: '{{m2_ty_le_von_khac}}' },
    { label: 'Tổng cộng', valTag: '{{von_dieu_le|number}}', pctTag: '{{ty_le_von_tong}}', bold: true },
  ];

  const rowsXml = [
    headerRow,
    ...sourceRows.map(
      (r) =>
        `<w:tr><w:trPr><w:cantSplit/></w:trPr>${[
          wCell({
            width: cols[0],
            contentXml: wPara([{ text: r.label, bold: r.bold, size: 24 }], {
              align: 'left',
              spaceBefore: 30,
              spaceAfter: 30,
              line: 235,
            }),
          }),
          wCell({
            width: cols[1],
            contentXml: wPara([{ text: r.valTag, bold: r.bold, size: 24 }], {
              align: 'right',
              spaceBefore: 30,
              spaceAfter: 30,
              line: 235,
            }),
          }),
          wCell({
            width: cols[2],
            contentXml: wPara([{ text: r.pctTag, bold: r.bold, size: 24 }], {
              align: 'center',
              spaceBefore: 30,
              spaceAfter: 30,
              line: 235,
            }),
          }),
        ].join('')}</w:tr>`
    ),
  ];

  return buildTableXml(cols, rowsXml, { bordered: true, cellPadLR: 65, cellPadTB: 45 });
}

/** Mục 8: Bảng Tài sản góp vốn 4 cột (6 loại tài sản + Tổng số, tổng 9468 dxa) */
function buildCapitalAssetsTable(): string {
  const cols = [620, 5148, 2550, 1150]; // sum = 9468
  const headerRow = `<w:tr><w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>${[
    wCell({
      width: cols[0],
      noWrap: true,
      contentXml: wPara([{ text: 'STT', bold: true, size: 24 }], {
        align: 'center',
        spaceBefore: 35,
        spaceAfter: 35,
        line: 230,
      }),
    }),
    wCell({
      width: cols[1],
      contentXml: wPara([{ text: 'Tài sản góp vốn', bold: true, size: 24 }], {
        align: 'center',
        spaceBefore: 35,
        spaceAfter: 35,
        line: 230,
      }),
    }),
    wCell({
      width: cols[2],
      contentXml: wPara(
        [
          { text: 'Giá trị vốn của từng tài sản trong vốn điều lệ ', bold: true, size: 23 },
          { text: '(bằng số, VNĐ)', bold: true, italic: true, size: 23 },
        ],
        { align: 'center', spaceBefore: 35, spaceAfter: 35, line: 230 }
      ),
    }),
    wCell({
      width: cols[3],
      contentXml: wPara([{ text: 'Tỷ lệ (%)', bold: true, size: 23 }], {
        align: 'center',
        spaceBefore: 35,
        spaceAfter: 35,
        line: 230,
      }),
    }),
  ].join('')}</w:tr>`;

  const assetRows: Array<{
    stt: string;
    runs: Array<RunOpt>;
    valTag: string;
    pctTag: string;
  }> = [
    {
      stt: '1',
      runs: [{ text: 'Đồng Việt Nam', size: 24 }],
      valTag: '{{von_dt_tien_vn}}',
      pctTag: '{{ty_le_dt_tien_vn}}',
    },
    {
      stt: '2',
      runs: [
        { text: 'Ngoại tệ tự do chuyển đổi ', size: 24 },
        { text: '(ghi rõ loại ngoại tệ, số tiền được góp bằng mỗi loại ngoại tệ)', italic: true, size: 24 },
      ],
      valTag: '{{von_dt_ngoai_te}}',
      pctTag: '{{ty_le_dt_ngoai_te}}',
    },
    {
      stt: '3',
      runs: [{ text: 'Vàng', size: 24 }],
      valTag: '{{von_dt_vang}}',
      pctTag: '{{ty_le_dt_vang}}',
    },
    {
      stt: '4',
      runs: [{ text: 'Quyền sử dụng đất', size: 24 }],
      valTag: '{{von_dt_quyen_sd_dat}}',
      pctTag: '{{ty_le_dt_quyen_sd_dat}}',
    },
    {
      stt: '5',
      runs: [{ text: 'Quyền sở hữu trí tuệ', size: 24 }],
      valTag: '{{von_dt_shtt}}',
      pctTag: '{{ty_le_dt_shtt}}',
    },
    {
      stt: '6',
      runs: [
        { text: 'Các tài sản khác ', size: 24 },
        {
          text: '(ghi rõ loại tài sản, số lượng và giá trị còn lại của mỗi loại tài sản, có thể lập thành danh mục riêng kèm theo hồ sơ đăng ký doanh nghiệp)',
          italic: true,
          size: 24,
        },
      ],
      valTag: '{{von_dt_tai_san_khac}}',
      pctTag: '{{ty_le_dt_tai_san_khac}}',
    },
  ];

  const rowsXml = [
    headerRow,
    ...assetRows.map(
      (r) =>
        `<w:tr><w:trPr><w:cantSplit/></w:trPr>${[
          wCell({
            width: cols[0],
            noWrap: true,
            contentXml: wPara([{ text: r.stt, size: 24 }], {
              align: 'center',
              spaceBefore: 30,
              spaceAfter: 30,
              line: 235,
            }),
          }),
          wCell({
            width: cols[1],
            contentXml: wPara(r.runs, {
              align: 'left',
              spaceBefore: 30,
              spaceAfter: 30,
              line: 235,
            }),
          }),
          wCell({
            width: cols[2],
            contentXml: wPara([{ text: r.valTag, size: 24 }], {
              align: 'right',
              spaceBefore: 30,
              spaceAfter: 30,
              line: 235,
            }),
          }),
          wCell({
            width: cols[3],
            contentXml: wPara([{ text: r.pctTag, size: 24 }], {
              align: 'center',
              spaceBefore: 30,
              spaceAfter: 30,
              line: 235,
            }),
          }),
        ].join('')}</w:tr>`
    ),
    `<w:tr><w:trPr><w:cantSplit/></w:trPr>${[
      wCell({
        width: cols[0] + cols[1],
        gridSpan: 2,
        contentXml: wPara([{ text: 'Tổng số', bold: true, size: 24 }], {
          align: 'center',
          spaceBefore: 35,
          spaceAfter: 35,
          line: 235,
        }),
      }),
      wCell({
        width: cols[2],
        contentXml: wPara([{ text: '{{von_dieu_le|number}}', bold: true, size: 24 }], {
          align: 'right',
          spaceBefore: 35,
          spaceAfter: 35,
          line: 235,
        }),
      }),
      wCell({
        width: cols[3],
        contentXml: wPara([{ text: '{{ty_le_von_tong}}', bold: true, size: 24 }], {
          align: 'center',
          spaceBefore: 35,
          spaceAfter: 35,
          line: 235,
        }),
      }),
    ].join('')}</w:tr>`,
  ];

  return buildTableXml(cols, rowsXml, { bordered: true, cellPadLR: 65, cellPadTB: 45 });
}

/** Mục 10: Bảng Thông tin đăng ký thuế (2 cột, chỉ tiêu 10.1 đến 10.9, mọi ô tích chọn căn thẳng cột dọc) */
function buildTaxRegistrationTable(): string {
  const sttW = 760;
  const contentW = 9468 - sttW; // 8708

  const headerRow = `<w:tr><w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>${[
    wCell({
      width: sttW,
      noWrap: true,
      contentXml: wPara([{ text: 'STT', bold: true, size: 24 }], {
        align: 'center',
        spaceBefore: 35,
        spaceAfter: 35,
        line: 235,
      }),
    }),
    wCell({
      width: contentW,
      contentXml: wPara([{ text: 'Các chỉ tiêu thông tin đăng ký thuế', bold: true, size: 24 }], {
        align: 'center',
        spaceBefore: 35,
        spaceAfter: 35,
        line: 235,
      }),
    }),
  ].join('')}</w:tr>`;

  const taxRow = (num: string, contentXml: string) =>
    `<w:tr><w:trPr><w:cantSplit/></w:trPr>${[
      wCell({
        width: sttW,
        vAlign: 'top',
        noWrap: true,
        contentXml: wPara([{ text: num, size: 24 }], {
          align: 'center',
          spaceBefore: 35,
          spaceAfter: 35,
          line: 240,
        }),
      }),
      wCell({
        width: contentW,
        vAlign: 'top',
        contentXml,
      }),
    ].join('')}</w:tr>`;

  const p24 = (runs: Array<string | RunOpt>, spaceAfter = 35) =>
    wPara(
      runs.map((r) => (typeof r === 'string' ? { text: r, size: 24 } : { size: 24, ...r })),
      { align: 'left', spaceBefore: 25, spaceAfter, line: 245 }
    );

  const row101 = taxRow(
    '10.1',
    [
      p24([
        { text: 'Thông tin về Giám đốc/Tổng giám đốc ' },
        { text: '(nếu có)', italic: true },
        { text: ':' },
      ]),
      p24([{ text: 'Họ, chữ đệm và tên Giám đốc/Tổng giám đốc: ' }, { text: '{{gd_ho_ten_hoa}}', bold: true }]),
      p24(['Ngày, tháng, năm sinh: {{gd_ngay_sinh}}']),
      p24(['Giới tính: {{gd_gioi_tinh}}']),
      p24(['Số định danh cá nhân: {{gd_so_dinh_danh}}']),
      p24(['Điện thoại: {{gd_dien_thoai}}'], 25),
    ].join('')
  );

  const row102 = taxRow(
    '10.2',
    [
      p24([
        { text: 'Thông tin về Kế toán trưởng/Phụ trách kế toán ' },
        { text: '(nếu có)', italic: true },
        { text: ':' },
      ]),
      p24(['Họ, chữ đệm và tên Kế toán trưởng/Phụ trách kế toán: {{ho_ten_ke_toan_truong}}']),
      p24(['Ngày, tháng, năm sinh: {{ke_toan_ngay_sinh}}']),
      p24(['Giới tính: {{ke_toan_gioi_tinh}}']),
      p24(['Số định danh cá nhân: {{so_dinh_danh_ke_toan}}']),
      p24(['Điện thoại: {{dien_thoai_ke_toan}}'], 25),
    ].join('')
  );

  const row103 = taxRow(
    '10.3',
    [
      p24([
        { text: 'Địa chỉ nhận thông báo thuế ' },
        { text: '(chỉ kê khai nếu địa chỉ nhận thông báo thuế khác địa chỉ trụ sở chính)', italic: true },
        { text: ':' },
      ]),
      p24(['Số nhà/phòng, ngách/hẻm, ngõ/kiệt, đường/phố/đại lộ, tổ/xóm/ấp/thôn: {{thue_so_nha}}']),
      p24(['Xã/Phường/Đặc khu: {{thue_xa_phuong}}']),
      p24(['Tỉnh/Thành phố trực thuộc trung ương: {{thue_tinh_thanh}}']),
      wTabRowPara(
        [
          [
            { text: 'Điện thoại (' },
            { text: 'nếu có', italic: true },
            { text: '): {{thue_dien_thoai}}' },
          ],
          [
            { text: 'Số fax (' },
            { text: 'nếu có', italic: true },
            { text: '): ' },
          ],
        ],
        [4400],
        { size: 24, spaceBefore: 20, spaceAfter: 25 }
      ),
      p24(
        [
          { text: 'Thư điện tử (' },
          { text: 'nếu có', italic: true },
          { text: '): {{thue_email}}' },
        ],
        25
      ),
    ].join('')
  );

  const row104 = taxRow(
    '10.4',
    p24(
      [
        { text: 'Ngày bắt đầu hoạt động' },
        { text: '10', superscript: true },
        { text: ' ' },
        {
          text: '(trường hợp doanh nghiệp dự kiến bắt đầu hoạt động kể từ ngày được cấp Giấy chứng nhận đăng ký doanh nghiệp thì không cần kê khai nội dung này)',
          italic: true,
        },
        { text: ': {{ngay_bat_dau_hoat_dong}}' },
      ],
      25
    )
  );

  const row105 = taxRow(
    '10.5',
    [
      p24([
        { text: 'Hình thức hạch toán ' },
        {
          text: '(Đánh dấu X vào một trong hai ô “Hạch toán độc lập” hoặc “Hạch toán phụ thuộc”. Trường hợp chọn ô “Hạch toán độc lập” mà thuộc đối tượng phải lập và gửi báo cáo tài chính hợp nhất cho cơ quan có thẩm quyền theo quy định thì chọn thêm ô “Có báo cáo tài chính hợp nhất”)',
          italic: true,
        },
        { text: ':' },
      ]),
      wTabRowPara(
        ['Hạch toán độc lập', '{{cb_ht_doc_lap}}', 'Có báo cáo tài chính hợp nhất', '{{cb_bctc_hop_nhat}}'],
        [2750, 3550, 7400],
        { size: 24, spaceBefore: 20, spaceAfter: 20 }
      ),
      wTabRowPara(
        ['Hạch toán phụ thuộc', '{{cb_ht_phu_thuoc}}'],
        [2750, 3550, 7400],
        { size: 24, spaceBefore: 20, spaceAfter: 25 }
      ),
    ].join('')
  );

  const row106 = taxRow(
    '10.6',
    [
      p24(['Năm tài chính:']),
      p24([
        { text: 'Áp dụng từ ngày {{nam_tai_chinh_tu}} đến ngày {{nam_tai_chinh_den}}' },
        { text: '11', superscript: true },
      ]),
      p24([{ text: '(ghi ngày, tháng bắt đầu và kết thúc niên độ kế toán)', italic: true }], 25),
    ].join('')
  );

  const row107 = taxRow(
    '10.7',
    p24(
      [
        { text: 'Tổng số lao động ' },
        { text: '(dự kiến)', italic: true },
        { text: ': {{tong_so_lao_dong_du_kien}}' },
      ],
      25
    )
  );

  const row108 = taxRow(
    '10.8',
    [
      p24(['Hoạt động theo dự án BOT/BTO/BT/BOO, BLT, BTL, O&M:']),
      wTabRowPara(['Có {{cb_bot_co}}', 'Không {{cb_bot_khong}}'], [3400], {
        size: 24,
        spaceBefore: 20,
        spaceAfter: 25,
      }),
    ].join('')
  );

  const row109 = taxRow(
    '10.9',
    [
      p24(
        [
          { text: 'Phương pháp tính thuế GTGT ' },
          { text: '(chọn 1 trong 4 phương pháp)', italic: true },
          { text: '12', superscript: true },
          { text: ':' },
        ],
        20
      ),
      wTabCheckboxPara('Khấu trừ', '{{cb_gtgt_khau_tru}}', 5600, 24, 20),
      wTabCheckboxPara('Trực tiếp trên GTGT', '{{cb_gtgt_tt_gtgt}}', 5600, 24, 20),
      wTabCheckboxPara('Trực tiếp trên doanh số', '{{cb_gtgt_tt_doanh_so}}', 5600, 24, 20),
      wTabCheckboxPara('Không phải nộp thuế GTGT', '{{cb_gtgt_khong_nop}}', 5600, 24, 25),
    ].join('')
  );

  return buildTableXml(
    [sttW, contentW],
    [headerRow, row101, row102, row103, row104, row105, row106, row107, row108, row109],
    { bordered: true, cellPadLR: 75, cellPadTB: 45 }
  );
}

/**
 * Tạo ArrayBuffer file .docx chuẩn Mẫu số 2 — Giấy đề nghị đăng ký Công ty TNHH một thành viên
 */
export function buildMau2DangKyTnhh1tvDocxBuffer(): ArrayBuffer {
  const blocks: string[] = [];

  // ==================== TRANG 1: QUỐC HIỆU & NGƯỜI ĐĂNG KÝ ====================
  blocks.push(
    wPara([{ text: 'Mẫu số 2', bold: true, size: 26 }], {
      align: 'right',
      spaceBefore: 0,
      spaceAfter: 40,
    }),
    wPara([{ text: 'CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM', bold: true, size: 26 }], {
      align: 'center',
      spaceBefore: 0,
      spaceAfter: 20,
      line: 240,
    }),
    wPara([{ text: 'Độc lập - Tự do - Hạnh phúc', bold: true, size: 26 }], {
      align: 'center',
      spaceBefore: 0,
      spaceAfter: 10,
      line: 240,
    }),
    wPara([{ text: '---------------', bold: true, size: 24 }], {
      align: 'center',
      spaceBefore: 0,
      spaceAfter: 45,
      line: 220,
    }),
    wPara([{ text: '{{noi_ky}}, {{ngay_ky|date}}', italic: true, size: 26 }], {
      align: 'center',
      spaceBefore: 10,
      spaceAfter: 85,
      line: 250,
    }),
    wPara([{ text: 'GIẤY ĐỀ NGHỊ ĐĂNG KÝ DOANH NGHIỆP', bold: true, size: 28 }], {
      align: 'center',
      spaceBefore: 15,
      spaceAfter: 20,
      line: 260,
    }),
    wPara([{ text: 'CÔNG TY TRÁCH NHIỆM HỮU HẠN MỘT THÀNH VIÊN', bold: true, size: 28 }], {
      align: 'center',
      spaceBefore: 0,
      spaceAfter: 110,
      line: 260,
    }),
    wPara(
      [
        { text: 'Kính gửi: ', size: 26 },
        { text: '{{co_quan_tiep_nhan}}', size: 26 },
      ],
      { align: 'center', spaceBefore: 25, spaceAfter: 75 }
    ),
    wPara(
      [
        { text: 'Tôi là', size: 26 },
        { text: '1', superscript: true, size: 26 },
        { text: ' (', size: 26 },
        { text: 'ghi họ tên bằng chữ in hoa', italic: true, size: 26 },
        { text: '): ', size: 26 },
        { text: '{{ndd_ho_ten_hoa}}', bold: true, size: 26 },
      ],
      { spaceBefore: 30, spaceAfter: 35 }
    ),
    wPara([{ text: 'Ngày, tháng, năm sinh: {{ndd_ngay_sinh}}', size: 26 }], {
      spaceBefore: 25,
      spaceAfter: 35,
    }),
    wPara([{ text: 'Giới tính: {{ndd_gioi_tinh}}', size: 26 }], {
      spaceBefore: 25,
      spaceAfter: 35,
    }),
    wPara([{ text: 'Số định danh cá nhân: {{ndd_so_dinh_danh}}', size: 26 }], {
      spaceBefore: 25,
      spaceAfter: 35,
    }),
    wPara(
      [
        { text: 'Địa chỉ liên lạc (', size: 26 },
        {
          text: 'chỉ kê khai nếu người đăng ký doanh nghiệp là người đại diện theo pháp luật',
          italic: true,
          size: 26,
        },
        { text: '):', size: 26 },
      ],
      { align: 'both', spaceBefore: 25, spaceAfter: 25 }
    ),
    wPara(
      [
        {
          text: 'Số nhà/phòng, ngách/hẻm, ngõ/kiệt, đường/phố/đại lộ, tổ/xóm/ấp/thôn: {{ndd_so_nha_duong_lien_lac}}',
          size: 26,
        },
      ],
      { spaceBefore: 20, spaceAfter: 30 }
    ),
    wPara([{ text: 'Xã/Phường/Đặc khu: {{ndd_xa_phuong_lien_lac}}', size: 26 }], {
      spaceBefore: 20,
      spaceAfter: 30,
    }),
    wPara([{ text: 'Tỉnh/Thành phố trực thuộc trung ương: {{ndd_tinh_thanh_lien_lac}}', size: 26 }], {
      spaceBefore: 20,
      spaceAfter: 30,
    }),
    wPara([{ text: 'Quốc gia: {{ndd_quoc_gia_lien_lac}}', size: 26 }], {
      spaceBefore: 20,
      spaceAfter: 30,
    }),
    wTabRowPara(
      [
        [
          { text: 'Điện thoại (' },
          { text: 'nếu có', italic: true },
          { text: '): {{ndd_dien_thoai}}' },
        ],
        [
          { text: 'Thư điện tử (' },
          { text: 'nếu có', italic: true },
          { text: '): {{ndd_email}}' },
        ],
      ],
      [4700],
      { size: 26, spaceBefore: 20, spaceAfter: 55 }
    ),
    wPara(
      [
        {
          text: 'Trường hợp không có số định danh cá nhân hoặc việc kết nối giữa Cơ sở dữ liệu quốc gia về đăng ký doanh nghiệp với Cơ sở dữ liệu quốc gia về dân cư bị gián đoạn thì đề nghị kê khai các thông tin cá nhân dưới đây:',
          italic: true,
          size: 25,
        },
      ],
      { align: 'both', spaceBefore: 35, spaceAfter: 45 }
    ),
    buildPersonBackupBox({
      danToc: '{{ndd_dan_toc}}',
      quocTich: '{{ndd_quoc_tich}}',
      ngayCap: '{{ndd_ngay_cap_giay_to}}',
      noiCap: '{{ndd_noi_cap_giay_to}}',
      soNhaTt: '{{ndd_so_nha_thuong_tru}}',
      xaPhuongTt: '{{ndd_xa_phuong_thuong_tru}}',
      tinhThanhTt: '{{ndd_tinh_thanh_thuong_tru}}',
      quocGiaTt: '{{ndd_quoc_gia_thuong_tru}}',
    }),

    // ==================== MỤC 1: TÌNH TRẠNG THÀNH LẬP ====================
    wPara(
      [
        {
          text: 'Đăng ký công ty trách nhiệm hữu hạn một thành viên do tôi là người đại diện theo pháp luật/Chủ tịch công ty/Chủ tịch Hội đồng thành viên',
          bold: true,
          size: 26,
        },
        { text: '2', bold: true, superscript: true, size: 26 },
        { text: ' với các nội dung sau:', bold: true, size: 26 },
      ],
      { align: 'both', spaceBefore: 100, spaceAfter: 45 }
    ),
    wPara(
      [
        { text: '1. Tình trạng thành lập ', bold: true, size: 26 },
        { text: '(đánh dấu X vào ô thích hợp):', italic: true, size: 26 },
      ],
      { spaceBefore: 35, spaceAfter: 30, keepNext: true }
    ),
    buildCheckboxListTable([
      { label: 'Thành lập mới', box: '{{cb_tinh_trang_moi}}' },
      { label: 'Thành lập trên cơ sở tách doanh nghiệp', box: '☐' },
      { label: 'Thành lập trên cơ sở chia doanh nghiệp', box: '☐' },
      { label: 'Thành lập trên cơ sở hợp nhất doanh nghiệp', box: '☐' },
      { label: 'Thành lập trên cơ sở chuyển đổi loại hình doanh nghiệp', box: '☐' },
      { label: 'Thành lập trên cơ sở chuyển đổi từ hộ kinh doanh', box: '{{cb_chuyen_doi_hkd}}' },
      {
        label: [
          'Thành lập trên cơ sở chuyển đổi từ cơ sở bảo trợ xã hội/quỹ xã hội/quỹ từ thiện',
          { text: '3', superscript: true },
        ],
        box: '{{cb_chuyen_doi_csbt}}',
      },
    ]),
    wPara(
      [
        { text: '- Lý do chuyển đổi loại hình doanh nghiệp: ', bold: true, size: 25 },
        {
          text: '(Quyết định của .../Thành viên không góp vốn/Tiếp nhận thành viên/cổ đông mới/...) ............................',
          italic: true,
          size: 25,
        },
      ],
      { align: 'both', spaceBefore: 60, spaceAfter: 35 }
    ),
    wPara(
      [
        {
          text: '- Thông tin về các doanh nghiệp bị chia, bị tách, bị hợp nhất, được chuyển đổi ',
          bold: true,
          size: 25,
        },
        {
          text: '(phải kê khai trong trường hợp thành lập công ty trên cơ sở chia, tách, hợp nhất, chuyển đổi loại hình doanh nghiệp):',
          italic: true,
          size: 25,
        },
      ],
      { align: 'both', spaceBefore: 35, spaceAfter: 30 }
    ),
    wPara(
      [
        { text: 'Tên doanh nghiệp (', size: 25 },
        { text: 'ghi bằng chữ in hoa', italic: true, size: 25 },
        { text: '): ..................................................................................', size: 25 },
      ],
      { spaceBefore: 20, spaceAfter: 25 }
    ),
    wPara(
      [{ text: 'Mã số doanh nghiệp/Mã số thuế: ...........................................................................', size: 25 }],
      { spaceBefore: 20, spaceAfter: 25 }
    ),
    wPara(
      [
        {
          text: 'Đề nghị Quý Cơ quan thực hiện chấm dứt tồn tại đối với doanh nghiệp bị chia, bị hợp nhất và các chi nhánh/văn phòng đại diện/địa điểm kinh doanh của doanh nghiệp bị chia, bị hợp nhất.',
          size: 25,
        },
      ],
      { align: 'both', spaceBefore: 20, spaceAfter: 45 }
    ),

    // Thông tin hộ kinh doanh chuyển đổi
    wPara(
      [
        { text: '- Thông tin về hộ kinh doanh được chuyển đổi ', bold: true, size: 25 },
        {
          text: '(phải kê khai trong trường hợp thành lập doanh nghiệp trên cơ sở chuyển đổi từ hộ kinh doanh):',
          italic: true,
          size: 25,
        },
      ],
      { align: 'both', spaceBefore: 45, spaceAfter: 30 }
    ),
    wPara(
      [
        { text: 'Tên hộ kinh doanh (', size: 25 },
        { text: 'ghi bằng chữ in hoa', italic: true, size: 25 },
        { text: '): ..................................................................................', size: 25 },
      ],
      { spaceBefore: 20, spaceAfter: 25 }
    ),
    wPara(
      [
        {
          text: 'Mã số hộ kinh doanh/Mã số đăng ký hộ kinh doanh/Mã số thuế: ....................................',
          size: 25,
        },
      ],
      { spaceBefore: 20, spaceAfter: 35 }
    ),
    wPara(
      [
        {
          text: 'Trường hợp không khai thác được thông tin về hộ kinh doanh được chuyển đổi từ Cơ sở dữ liệu về đăng ký hộ kinh doanh hoặc thông tin khai thác được về hộ kinh doanh được chuyển đổi từ Cơ sở dữ liệu về đăng ký hộ kinh doanh không đầy đủ, không chính xác thì kê khai thêm các nội dung sau:',
          italic: true,
          size: 24,
        },
      ],
      { align: 'both', spaceBefore: 20, spaceAfter: 35 }
    ),
    buildBoxedPanel([
      wPara([{ text: 'Địa chỉ trụ sở hộ kinh doanh: ....................................................................................', size: 24 }], {
        spaceBefore: 18,
        spaceAfter: 25,
      }),
      wPara([{ text: 'Tên chủ hộ kinh doanh: ...............................................................................................', size: 24 }], {
        spaceBefore: 18,
        spaceAfter: 25,
      }),
      wPara(
        [
          { text: 'Loại giấy tờ pháp lý của cá nhân (', size: 24 },
          {
            text: 'kê khai theo giấy tờ pháp lý của cá nhân được ghi trên Giấy chứng nhận đăng ký thuế của hộ kinh doanh',
            italic: true,
            size: 24,
          },
          { text: '):', size: 24 },
        ],
        { align: 'both', spaceBefore: 18, spaceAfter: 22 }
      ),
      wTabRowPara(['☐ Chứng minh nhân dân', '☐ Căn cước công dân'], [4500], {
        size: 24,
        spaceBefore: 15,
        spaceAfter: 18,
      }),
      wTabRowPara(
        [
          '☐ Hộ chiếu',
          [
            { text: '☐ Loại khác (', size: 24 },
            { text: 'ghi rõ', italic: true, size: 24 },
            { text: '): ..............................', size: 24 },
          ],
        ],
        [4500],
        { size: 24, spaceBefore: 15, spaceAfter: 25 }
      ),
      wPara(
        [
          { text: 'Số giấy tờ pháp lý của cá nhân (', size: 24 },
          {
            text: 'kê khai theo giấy tờ pháp lý của cá nhân được ghi trên Giấy chứng nhận đăng ký thuế của hộ kinh doanh',
            italic: true,
            size: 24,
          },
          { text: '): ..............................', size: 24 },
        ],
        { align: 'both', spaceBefore: 18, spaceAfter: 25 }
      ),
      wPara(
        [
          { text: 'Ngày cấp: ..../..../........   Nơi cấp: ..............................   Ngày hết hạn (', size: 24 },
          { text: 'nếu có', italic: true, size: 24 },
          { text: '): ..../..../........', size: 24 },
        ],
        { spaceBefore: 18, spaceAfter: 18 }
      ),
    ]),

    // Thông tin cơ sở bảo trợ xã hội / quỹ xã hội / quỹ từ thiện chuyển đổi
    wPara(
      [
        {
          text: '- Thông tin về cơ sở bảo trợ xã hội/quỹ xã hội/quỹ từ thiện được chuyển đổi ',
          bold: true,
          size: 25,
        },
        {
          text: '(phải kê khai trong trường hợp thành lập doanh nghiệp xã hội trên cơ sở chuyển đổi từ cơ sở bảo trợ xã hội/quỹ xã hội/quỹ từ thiện):',
          italic: true,
          size: 25,
        },
      ],
      { align: 'both', spaceBefore: 65, spaceAfter: 30 }
    ),
    wPara(
      [
        { text: 'Tên cơ sở bảo trợ xã hội/quỹ xã hội/quỹ từ thiện (', size: 25 },
        { text: 'ghi bằng chữ in hoa', italic: true, size: 25 },
        { text: '): ................................', size: 25 },
      ],
      { spaceBefore: 18, spaceAfter: 25 }
    ),
    wPara(
      [
        {
          text: 'Số Giấy chứng nhận đăng ký thành lập (Đối với cơ sở bảo trợ xã hội)/Số Giấy phép thành lập và công nhận điều lệ quỹ (Đối với quỹ xã hội/quỹ từ thiện): ................ Ngày cấp: ..../..../........ Nơi cấp: ......................',
          size: 25,
        },
      ],
      { align: 'both', spaceBefore: 18, spaceAfter: 25 }
    ),
    wPara(
      [
        { text: 'Mã số thuế của cơ sở bảo trợ xã hội/quỹ xã hội/quỹ từ thiện (', size: 25 },
        { text: 'chỉ kê khai mã số thuế 10 số', italic: true, size: 25 },
        { text: '): ............................', size: 25 },
      ],
      { spaceBefore: 18, spaceAfter: 25 }
    ),
    wPara([{ text: 'Địa chỉ trụ sở chính: ...................................................................................................', size: 25 }], {
      spaceBefore: 18,
      spaceAfter: 25,
    }),
    wPara([{ text: 'Tên người đại diện cơ sở bảo trợ xã hội/quỹ xã hội/quỹ từ thiện: .......................................', size: 25 }], {
      spaceBefore: 18,
      spaceAfter: 25,
    }),
    wPara(
      [
        { text: 'Loại giấy tờ pháp lý của cá nhân (', size: 25 },
        {
          text: 'kê khai theo giấy tờ pháp lý của cá nhân được ghi trên Giấy chứng nhận đăng ký thuế của cơ sở bảo trợ xã hội/quỹ xã hội/quỹ từ thiện',
          italic: true,
          size: 25,
        },
        { text: '):', size: 25 },
      ],
      { align: 'both', spaceBefore: 18, spaceAfter: 20 }
    ),
    wTabRowPara(['☐ Chứng minh nhân dân', '☐ Căn cước công dân'], [4500], {
      size: 25,
      spaceBefore: 15,
      spaceAfter: 18,
    }),
    wTabRowPara(
      [
        '☐ Hộ chiếu',
        [
          { text: '☐ Loại khác (', size: 25 },
          { text: 'ghi rõ', italic: true, size: 25 },
          { text: '): ..............................', size: 25 },
        ],
      ],
      [4500],
      { size: 25, spaceBefore: 15, spaceAfter: 25 }
    ),
    wPara(
      [
        { text: 'Số giấy tờ pháp lý của cá nhân (', size: 25 },
        {
          text: 'kê khai theo giấy tờ pháp lý của cá nhân được ghi trên Giấy chứng nhận đăng ký thuế của cơ sở bảo trợ xã hội/quỹ xã hội/quỹ từ thiện',
          italic: true,
          size: 25,
        },
        { text: '): ............................', size: 25 },
      ],
      { align: 'both', spaceBefore: 18, spaceAfter: 20 }
    ),
    wPara(
      [
        { text: 'Ngày cấp: ..../..../........   Nơi cấp: .....................   Ngày hết hạn (', size: 25 },
        { text: 'nếu có', italic: true, size: 25 },
        { text: '): ..../..../....', size: 25 },
      ],
      { spaceBefore: 15, spaceAfter: 40 }
    ),

    // Loại hình đặc thù (đầu tư đặc biệt, DN xã hội, CTCK)
    wPara(
      [
        {
          text: '- Doanh nghiệp thực hiện dự án đầu tư được đăng ký đầu tư theo thủ tục đầu tư đặc biệt   ☐',
          bold: true,
          size: 25,
        },
      ],
      { spaceBefore: 30, spaceAfter: 30 }
    ),
    wPara(
      [
        { text: '☐ Doanh nghiệp xã hội ', bold: true, size: 25 },
        {
          text: '(Đánh dấu X vào ô vuông nếu là doanh nghiệp xã hội và kèm theo hồ sơ phải có Cam kết thực hiện mục tiêu xã hội, môi trường)',
          bold: true,
          italic: true,
          size: 25,
        },
      ],
      { align: 'both', spaceBefore: 20, spaceAfter: 30 }
    ),
    wPara(
      [
        {
          text: '☐ Công ty chứng khoán/Công ty quản lý quỹ đầu tư chứng khoán/Công ty đầu tư chứng khoán: ',
          bold: true,
          size: 25,
        },
        {
          text: '(Đánh dấu X nếu là Công ty chứng khoán/Công ty quản lý quỹ đầu tư chứng khoán/Công ty đầu tư chứng khoán và kê khai thêm các thông tin sau đây)',
          italic: true,
          size: 25,
        },
      ],
      { align: 'both', spaceBefore: 20, spaceAfter: 25 }
    ),
    wPara(
      [
        {
          text: 'Giấy phép thành lập và hoạt động số: ................ do Ủy ban Chứng khoán Nhà nước cấp ngày: ..../..../........ (',
          size: 25,
        },
        { text: 'nếu có', italic: true, size: 25 },
        { text: ')', size: 25 },
      ],
      { spaceBefore: 15, spaceAfter: 65 }
    ),

    // ==================== MỤC 2: TÊN CÔNG TY ====================
    wPara([{ text: '2. Tên công ty:', bold: true, size: 26 }], {
      spaceBefore: 60,
      spaceAfter: 35,
      keepNext: true,
    }),
    wPara(
      [
        { text: 'Tên công ty viết bằng tiếng Việt (', size: 26 },
        { text: 'ghi bằng chữ in hoa', italic: true, size: 26 },
        { text: '): ', size: 26 },
        { text: '{{ten_cong_ty_hoa}}', bold: true, size: 26 },
      ],
      { spaceBefore: 20, spaceAfter: 30 }
    ),
    wPara(
      [
        { text: 'Tên công ty viết bằng tiếng nước ngoài (', size: 26 },
        { text: 'nếu có', italic: true, size: 26 },
        { text: '): {{ten_nuoc_ngoai}}', size: 26 },
      ],
      { spaceBefore: 20, spaceAfter: 30 }
    ),
    wPara(
      [
        { text: 'Tên công ty viết tắt (', size: 26 },
        { text: 'nếu có', italic: true, size: 26 },
        { text: '): {{ten_viet_tat}}', size: 26 },
      ],
      { spaceBefore: 20, spaceAfter: 50 }
    ),

    // ==================== MỤC 3: ĐỊA CHỈ TRỤ SỞ CHÍNH ====================
    wPara([{ text: '3. Địa chỉ trụ sở chính:', bold: true, size: 26 }], {
      spaceBefore: 55,
      spaceAfter: 35,
      keepNext: true,
    }),
    wPara(
      [
        {
          text: 'Số nhà/phòng, ngách/hẻm, ngõ/kiệt, đường/phố/đại lộ, tổ/xóm/ấp/thôn: {{so_nha_duong}}',
          size: 26,
        },
      ],
      { spaceBefore: 20, spaceAfter: 30 }
    ),
    wPara([{ text: 'Xã/Phường/Đặc khu: {{xa_phuong}}', size: 26 }], {
      spaceBefore: 20,
      spaceAfter: 30,
    }),
    wPara([{ text: 'Tỉnh/Thành phố trực thuộc trung ương: {{tinh_thanh_pho}}', size: 26 }], {
      spaceBefore: 20,
      spaceAfter: 30,
    }),
    wTabRowPara(
      [
        'Điện thoại: {{dien_thoai}}',
        [
          { text: 'Số fax (' },
          { text: 'nếu có', italic: true },
          { text: '): {{fax}}' },
        ],
      ],
      [4700],
      { size: 26, spaceBefore: 20, spaceAfter: 30 }
    ),
    wTabRowPara(
      [
        [
          { text: 'Thư điện tử (' },
          { text: 'nếu có', italic: true },
          { text: '): {{email}}' },
        ],
        [
          { text: 'Website (' },
          { text: 'nếu có', italic: true },
          { text: '): {{website}}' },
        ],
      ],
      [4700],
      { size: 26, spaceBefore: 20, spaceAfter: 40 }
    ),
    wPara(
      [
        { text: '- Doanh nghiệp nằm trong ', size: 26 },
        {
          text: '(Doanh nghiệp phải đánh dấu X vào ô vuông tương ứng với khu công nghệ cao nếu nộp hồ sơ tới Ban quản lý khu công nghệ cao):',
          italic: true,
          size: 25,
        },
      ],
      { align: 'both', spaceBefore: 25, spaceAfter: 25 }
    ),
    buildCheckboxListTable(
      [
        { label: 'Khu công nghiệp', box: '☐' },
        { label: 'Khu chế xuất', box: '☐' },
        { label: 'Khu kinh tế', box: '☐' },
        { label: 'Khu công nghệ cao', box: '☐' },
      ],
      6800,
      25
    ),
    wPara(
      [
        {
          text: '- Doanh nghiệp có Giấy chứng nhận quyền sử dụng đất tại đảo và xã, phường biên giới; xã, phường ven biển; khu vực khác có ảnh hưởng đến quốc phòng, an ninh',
          size: 25,
        },
        { text: '4', superscript: true, size: 25 },
        { text: ':', size: 25 },
      ],
      { align: 'both', spaceBefore: 35, spaceAfter: 20 }
    ),
    wTabRowPara(['Có {{cb_dat_bien_gioi_co}}', 'Không {{cb_dat_bien_gioi_khong}}'], [2400], {
      size: 25,
      spaceBefore: 15,
      spaceAfter: 50,
    }),

    // ==================== MỤC 4: NGÀNH, NGHỀ KINH DOANH ====================
    wPara(
      [
        { text: '4. Ngành, nghề kinh doanh ', bold: true, size: 26 },
        {
          text: '(ghi tên và mã theo ngành cấp 4 trong Hệ thống ngành kinh tế của Việt Nam):',
          italic: true,
          size: 26,
        },
      ],
      { spaceBefore: 75, spaceAfter: 40, keepNext: true }
    ),
    buildBusinessLinesTable(),

    // ==================== MỤC 5: CHỦ SỞ HỮU ====================
    wPara([{ text: '5. Chủ sở hữu:', bold: true, size: 26 }], {
      spaceBefore: 95,
      spaceAfter: 35,
      keepNext: true,
    }),

    // 5a. Chủ sở hữu là cá nhân
    wPara([{ text: 'a) Đối với chủ sở hữu là cá nhân:', bold: true, italic: true, size: 26 }], {
      spaceBefore: 25,
      spaceAfter: 30,
      keepNext: true,
    }),
    wPara([{ text: '- Thông tin về chủ sở hữu:', size: 26 }], { spaceBefore: 20, spaceAfter: 25 }),
    wPara(
      [
        { text: 'Họ, chữ đệm và tên chủ sở hữu (', size: 26 },
        { text: 'ghi bằng chữ in hoa', italic: true, size: 26 },
        { text: '): ', size: 26 },
        { text: '{{m2_cn_ho_ten_hoa}}', bold: true, size: 26 },
      ],
      { spaceBefore: 20, spaceAfter: 30 }
    ),
    wPara([{ text: 'Ngày, tháng, năm sinh: {{m2_cn_ngay_sinh}}', size: 26 }], {
      spaceBefore: 20,
      spaceAfter: 30,
    }),
    wPara([{ text: 'Giới tính: {{m2_cn_gioi_tinh}}', size: 26 }], {
      spaceBefore: 20,
      spaceAfter: 30,
    }),
    wPara([{ text: 'Số định danh cá nhân: {{m2_cn_so_dinh_danh}}', size: 26 }], {
      spaceBefore: 20,
      spaceAfter: 30,
    }),
    wPara([{ text: 'Địa chỉ liên lạc:', size: 26 }], { spaceBefore: 20, spaceAfter: 20 }),
    wPara(
      [
        {
          text: 'Số nhà/phòng, ngách/hẻm, ngõ/kiệt, đường/phố/đại lộ, tổ/xóm/ấp/thôn: {{m2_cn_so_nha_ll}}',
          size: 26,
        },
      ],
      { spaceBefore: 18, spaceAfter: 28 }
    ),
    wPara([{ text: 'Xã/Phường/Đặc khu: {{m2_cn_xa_phuong_ll}}', size: 26 }], {
      spaceBefore: 18,
      spaceAfter: 28,
    }),
    wPara([{ text: 'Tỉnh/Thành phố trực thuộc trung ương: {{m2_cn_tinh_thanh_ll}}', size: 26 }], {
      spaceBefore: 18,
      spaceAfter: 28,
    }),
    wPara([{ text: 'Quốc gia: {{m2_cn_quoc_gia_ll}}', size: 26 }], {
      spaceBefore: 18,
      spaceAfter: 28,
    }),
    wTabRowPara(
      [
        [
          { text: 'Điện thoại (' },
          { text: 'nếu có', italic: true },
          { text: '): {{m2_cn_dien_thoai}}' },
        ],
        [
          { text: 'Thư điện tử (' },
          { text: 'nếu có', italic: true },
          { text: '): {{m2_cn_email}}' },
        ],
      ],
      [4700],
      { size: 26, spaceBefore: 18, spaceAfter: 45 }
    ),
    wPara(
      [
        {
          text: 'Trường hợp không có số định danh cá nhân hoặc việc kết nối giữa Cơ sở dữ liệu quốc gia về đăng ký doanh nghiệp với Cơ sở dữ liệu quốc gia về dân cư bị gián đoạn thì đề nghị kê khai các thông tin cá nhân dưới đây:',
          italic: true,
          size: 25,
        },
      ],
      { align: 'both', spaceBefore: 25, spaceAfter: 40 }
    ),
    buildPersonBackupBox({
      danToc: '{{m2_cn_dan_toc}}',
      quocTich: '{{m2_cn_quoc_tich}}',
      ngayCap: '{{m2_cn_ngay_cap}}',
      noiCap: '{{m2_cn_noi_cap}}',
      soNhaTt: '{{m2_cn_so_nha_tt}}',
      xaPhuongTt: '{{m2_cn_xa_phuong_tt}}',
      tinhThanhTt: '{{m2_cn_tinh_thanh_tt}}',
      quocGiaTt: '{{m2_cn_quoc_gia_tt}}',
    }),
    wPara(
      [
        { text: '- Thông tin về Giấy chứng nhận đăng ký đầu tư ', size: 25 },
        {
          text: '(chỉ kê khai nếu chủ sở hữu là nhà đầu tư nước ngoài được cấp Giấy chứng nhận đăng ký đầu tư theo quy định của pháp luật – nếu có):',
          italic: true,
          size: 25,
        },
      ],
      { align: 'both', spaceBefore: 45, spaceAfter: 25 }
    ),
    wPara([{ text: 'Mã số dự án: ...............................................................................................', size: 25 }], {
      spaceBefore: 18,
      spaceAfter: 25,
    }),
    wPara(
      [{ text: 'Ngày cấp: ....../....../..........          Cơ quan cấp: ....................................................', size: 25 }],
      { spaceBefore: 18, spaceAfter: 55 }
    ),

    // 5b. Chủ sở hữu là tổ chức
    wPara([{ text: 'b) Đối với chủ sở hữu là tổ chức:', bold: true, italic: true, size: 26 }], {
      spaceBefore: 45,
      spaceAfter: 30,
      keepNext: true,
    }),
    wPara([{ text: '- Thông tin về chủ sở hữu:', size: 26 }], { spaceBefore: 20, spaceAfter: 25 }),
    wPara(
      [
        { text: 'Tên tổ chức (', size: 26 },
        { text: 'ghi bằng chữ in hoa', italic: true, size: 26 },
        { text: '): ', size: 26 },
        { text: '{{m2_tc_ten_hoa}}', bold: true, size: 26 },
      ],
      { spaceBefore: 20, spaceAfter: 30 }
    ),
    wPara([{ text: 'Mã số doanh nghiệp/Số Quyết định thành lập: {{m2_tc_ma_so}}', size: 26 }], {
      spaceBefore: 20,
      spaceAfter: 30,
    }),
    wTabRowPara(
      ['Ngày cấp: {{m2_tc_ngay_cap}}', 'Nơi cấp: {{m2_tc_noi_cap}}'],
      [3500],
      { size: 26, spaceBefore: 20, spaceAfter: 30 }
    ),
    wPara([{ text: 'Địa chỉ trụ sở chính:', size: 26 }], { spaceBefore: 20, spaceAfter: 20 }),
    wPara(
      [
        {
          text: 'Số nhà/phòng, ngách/hẻm, ngõ/kiệt, đường/phố/đại lộ, tổ/xóm/ấp/thôn: {{m2_tc_so_nha}}',
          size: 26,
        },
      ],
      { spaceBefore: 18, spaceAfter: 28 }
    ),
    wPara([{ text: 'Xã/Phường/Đặc khu: {{m2_tc_xa_phuong}}', size: 26 }], {
      spaceBefore: 18,
      spaceAfter: 28,
    }),
    wPara([{ text: 'Tỉnh/Thành phố trực thuộc trung ương: {{m2_tc_tinh_thanh}}', size: 26 }], {
      spaceBefore: 18,
      spaceAfter: 28,
    }),
    wPara([{ text: 'Quốc gia: {{m2_tc_quoc_gia}}', size: 26 }], {
      spaceBefore: 18,
      spaceAfter: 28,
    }),
    wTabRowPara(
      [
        [
          { text: 'Điện thoại (' },
          { text: 'nếu có', italic: true },
          { text: '): {{m2_tc_dien_thoai}}' },
        ],
        [
          { text: 'Số fax (' },
          { text: 'nếu có', italic: true },
          { text: '): ' },
        ],
      ],
      [4700],
      { size: 26, spaceBefore: 18, spaceAfter: 28 }
    ),
    wTabRowPara(
      [
        [
          { text: 'Thư điện tử (' },
          { text: 'nếu có', italic: true },
          { text: '): {{m2_tc_email}}' },
        ],
        [
          { text: 'Website (' },
          { text: 'nếu có', italic: true },
          { text: '): ' },
        ],
      ],
      [4700],
      { size: 26, spaceBefore: 18, spaceAfter: 40 }
    ),
    wPara(
      [
        {
          text: '- Thông tin về người đại diện theo pháp luật/người đại diện theo ủy quyền của chủ sở hữu:',
          size: 25,
        },
      ],
      { spaceBefore: 25, spaceAfter: 30, keepNext: true }
    ),
    buildOrgOwnerRepsTable(),
    wPara(
      [
        { text: '- Thông tin về Giấy chứng nhận đăng ký đầu tư ', size: 25 },
        {
          text: '(chỉ kê khai nếu chủ sở hữu là nhà đầu tư nước ngoài được cấp Giấy chứng nhận đăng ký dự án đầu tư theo quy định của pháp luật – nếu có):',
          italic: true,
          size: 25,
        },
      ],
      { align: 'both', spaceBefore: 45, spaceAfter: 25 }
    ),
    wPara([{ text: 'Mã số dự án: ...............................................................................................', size: 25 }], {
      spaceBefore: 18,
      spaceAfter: 25,
    }),
    wPara(
      [{ text: 'Ngày cấp: ....../....../..........          Cơ quan cấp: ....................................................', size: 25 }],
      { spaceBefore: 18, spaceAfter: 40 }
    ),
    wPara([{ text: '- Mô hình tổ chức công ty:', size: 26 }], {
      spaceBefore: 25,
      spaceAfter: 25,
      keepNext: true,
    }),
    buildCheckboxListTable(
      [
        { label: 'Hội đồng thành viên, Giám đốc hoặc Tổng Giám đốc', box: '{{cb_mo_hinh_hdtv}}' },
        { label: 'Chủ tịch công ty, Giám đốc hoặc Tổng Giám đốc', box: '{{cb_mo_hinh_ctct}}' },
      ],
      8200,
      25
    ),

    // ==================== MỤC 6: VỐN ĐIỀU LỆ ====================
    wPara([{ text: '6. Vốn điều lệ:', bold: true, size: 26 }], {
      spaceBefore: 90,
      spaceAfter: 35,
      keepNext: true,
    }),
    wPara(
      [
        { text: 'Vốn điều lệ (', size: 26 },
        { text: 'bằng số; VNĐ', italic: true, size: 26 },
        { text: '): ', size: 26 },
        { text: '{{von_dieu_le|number}}', bold: true, size: 26 },
      ],
      { spaceBefore: 20, spaceAfter: 30 }
    ),
    wPara(
      [
        { text: 'Vốn điều lệ (', size: 26 },
        { text: 'bằng chữ; VNĐ', italic: true, size: 26 },
        { text: '): {{von_dieu_le_chu}}', size: 26 },
      ],
      { spaceBefore: 20, spaceAfter: 30 }
    ),
    wPara(
      [
        { text: 'Giá trị tương đương theo đơn vị tiền nước ngoài (', size: 26 },
        { text: 'nếu có, bằng số, loại ngoại tệ', italic: true, size: 26 },
        { text: '): .........................', size: 26 },
      ],
      { spaceBefore: 20, spaceAfter: 30 }
    ),
    wPara(
      [
        {
          text: 'Có hiển thị thông tin về giá trị tương đương theo đơn vị tiền tệ nước ngoài trên Giấy chứng nhận đăng ký doanh nghiệp hay không?',
          size: 26,
        },
      ],
      { align: 'both', spaceBefore: 20, spaceAfter: 20 }
    ),
    wTabRowPara(['Có {{cb_hien_thi_ngoai_te_co}}', 'Không {{cb_hien_thi_ngoai_te_khong}}'], [2400], {
      size: 26,
      spaceBefore: 15,
      spaceAfter: 50,
    }),

    // ==================== MỤC 7: NGUỒN VỐN ĐIỀU LỆ ====================
    wPara([{ text: '7. Nguồn vốn điều lệ:', bold: true, size: 26 }], {
      spaceBefore: 70,
      spaceAfter: 35,
      keepNext: true,
    }),
    buildCapitalSourcesTable(),

    // ==================== MỤC 8: TÀI SẢN GÓP VỐN ====================
    wPara([{ text: '8. Tài sản góp vốn:', bold: true, size: 26 }], {
      spaceBefore: 85,
      spaceAfter: 35,
      keepNext: true,
    }),
    buildCapitalAssetsTable(),

    // ==================== MỤC 9: NGƯỜI ĐẠI DIỆN THEO PHÁP LUẬT ====================
    wPara(
      [
        { text: '9. Người đại diện theo pháp luật', bold: true, size: 26 },
        { text: '9', bold: true, superscript: true, size: 26 },
        { text: ':', bold: true, size: 26 },
      ],
      {
        spaceBefore: 95,
        spaceAfter: 35,
        keepNext: true,
      }
    ),
    wPara([{ text: '{#nguoi_dai_dien}', size: 24 }], { spaceBefore: 0, spaceAfter: 0, line: 200 }),
    wPara(
      [
        { text: 'Họ, chữ đệm và tên (', size: 26 },
        { text: 'ghi bằng chữ in hoa', italic: true, size: 26 },
        { text: '): ', size: 26 },
        { text: '{{ho_ten_hoa}}', bold: true, size: 26 },
      ],
      { spaceBefore: 25, spaceAfter: 30 }
    ),
    wPara([{ text: 'Ngày, tháng, năm sinh: {{ngay_sinh}}', size: 26 }], {
      spaceBefore: 20,
      spaceAfter: 30,
    }),
    wPara([{ text: 'Giới tính: {{gioi_tinh}}', size: 26 }], {
      spaceBefore: 20,
      spaceAfter: 30,
    }),
    wPara([{ text: 'Số định danh cá nhân: {{so_dinh_danh}}', size: 26 }], {
      spaceBefore: 20,
      spaceAfter: 30,
    }),
    wPara([{ text: 'Chức danh: {{chuc_danh}}', size: 26 }], {
      spaceBefore: 20,
      spaceAfter: 30,
    }),
    wPara([{ text: 'Địa chỉ liên lạc:', size: 26 }], { spaceBefore: 20, spaceAfter: 20 }),
    wPara(
      [
        {
          text: 'Số nhà/phòng, ngách/hẻm, ngõ/kiệt, đường/phố/đại lộ, tổ/xóm/ấp/thôn: {{so_nha_duong_lien_lac}}',
          size: 26,
        },
      ],
      { spaceBefore: 18, spaceAfter: 28 }
    ),
    wPara([{ text: 'Xã/Phường/Đặc khu: {{xa_phuong_lien_lac}}', size: 26 }], {
      spaceBefore: 18,
      spaceAfter: 28,
    }),
    wPara([{ text: 'Tỉnh/Thành phố trực thuộc trung ương: {{tinh_thanh_lien_lac}}', size: 26 }], {
      spaceBefore: 18,
      spaceAfter: 28,
    }),
    wPara([{ text: 'Quốc gia: {{quoc_gia_lien_lac}}', size: 26 }], {
      spaceBefore: 18,
      spaceAfter: 28,
    }),
    wTabRowPara(
      [
        [
          { text: 'Điện thoại (' },
          { text: 'nếu có', italic: true },
          { text: '): {{dien_thoai}}' },
        ],
        [
          { text: 'Thư điện tử (' },
          { text: 'nếu có', italic: true },
          { text: '): {{email}}' },
        ],
      ],
      [4700],
      { size: 26, spaceBefore: 18, spaceAfter: 45 }
    ),
    wPara(
      [
        {
          text: 'Trường hợp không có số định danh cá nhân hoặc việc kết nối giữa Cơ sở dữ liệu quốc gia về đăng ký doanh nghiệp với Cơ sở dữ liệu quốc gia về dân cư bị gián đoạn thì đề nghị kê khai các thông tin cá nhân dưới đây:',
          italic: true,
          size: 25,
        },
      ],
      { align: 'both', spaceBefore: 25, spaceAfter: 40 }
    ),
    buildPersonBackupBox({
      danToc: '{{dan_toc}}',
      quocTich: '{{quoc_tich}}',
      ngayCap: '{{ngay_cap_giay_to}}',
      noiCap: '{{noi_cap_giay_to}}',
      soNhaTt: '{{so_nha_duong_thuong_tru}}',
      xaPhuongTt: '{{xa_phuong_thuong_tru}}',
      tinhThanhTt: '{{tinh_thanh_thuong_tru}}',
      quocGiaTt: '{{quoc_gia_thuong_tru}}',
    }),
    wPara([{ text: '{/nguoi_dai_dien}', size: 24 }], { spaceBefore: 0, spaceAfter: 30, line: 200 }),

    // ==================== MỤC 10: THÔNG TIN ĐĂNG KÝ THUẾ ====================
    wPara([{ text: '10. Thông tin đăng ký thuế:', bold: true, size: 26 }], {
      spaceBefore: 90,
      spaceAfter: 40,
      keepNext: true,
    }),
    buildTaxRegistrationTable(),

    // ==================== MỤC 11: THÔNG TIN ĐÓNG BHXH ====================
    wPara(
      [
        { text: '11. Thông tin về việc đóng bảo hiểm xã hội', bold: true, size: 26 },
        { text: '13', bold: true, superscript: true, size: 26 },
        { text: ':', bold: true, size: 26 },
      ],
      {
        spaceBefore: 95,
        spaceAfter: 35,
        keepNext: true,
      }
    ),
    wPara(
      [
        { text: 'Phương thức đóng bảo hiểm xã hội (', size: 26 },
        { text: 'chọn 1 trong 3 phương thức', italic: true, size: 26 },
        { text: '):', size: 26 },
      ],
      { spaceBefore: 20, spaceAfter: 30 }
    ),
    wTabRowPara(
      [
        '{{cb_bhxh_thang}} Hàng tháng',
        '{{cb_bhxh_3thang}} 03 tháng một lần',
        '{{cb_bhxh_6thang}} 06 tháng một lần',
      ],
      [3150, 6300],
      { size: 26, spaceBefore: 18, spaceAfter: 50 }
    ),
    wPara([{ text: 'Lưu ý:', bold: true, italic: true, size: 25 }], {
      spaceBefore: 18,
      spaceAfter: 20,
    }),
    wPara(
      [
        {
          text: '- Doanh nghiệp đăng ký ngành, nghề kinh doanh chính là nông nghiệp, lâm nghiệp, ngư nghiệp, diêm nghiệp và trả lương theo sản phẩm, theo khoán: có thể lựa chọn 1 trong 3 phương thức đóng bảo hiểm xã hội: hàng tháng, 03 tháng một lần, 06 tháng một lần.',
          size: 25,
        },
      ],
      { align: 'both', spaceBefore: 18, spaceAfter: 25 }
    ),
    wPara(
      [
        {
          text: '- Doanh nghiệp đăng ký ngành, nghề kinh doanh chính khác: đánh dấu vào phương thức đóng bảo hiểm xã hội hàng tháng.',
          size: 25,
        },
      ],
      { align: 'both', spaceBefore: 18, spaceAfter: 55 }
    ),

    // ==================== MỤC 12: CHỦ SỞ HỮU HƯỞNG LỢI & CAM KẾT ====================
    wPara([{ text: '12. Thông tin về chủ sở hữu hưởng lợi của doanh nghiệp:', bold: true, size: 26 }], {
      spaceBefore: 45,
      spaceAfter: 30,
      keepNext: true,
    }),
    wPara(
      [
        {
          text: 'Doanh nghiệp kê khai thông tin về chủ sở hữu hưởng lợi của doanh nghiệp theo Mẫu số 10 ban hành kèm theo Thông tư này.',
          size: 26,
        },
      ],
      { align: 'both', spaceBefore: 18, spaceAfter: 40 }
    ),
    wPara(
      [
        {
          text: 'Trường hợp hồ sơ đăng ký doanh nghiệp hợp lệ, đề nghị Quý Cơ quan đăng công bố nội dung đăng ký doanh nghiệp trên Cổng thông tin quốc gia về đăng ký doanh nghiệp.',
          size: 26,
        },
      ],
      { align: 'both', spaceBefore: 25, spaceAfter: 40 }
    ),
    wPara([{ text: '{#co_von_nuoc_ngoai}', size: 24 }], { spaceBefore: 0, spaceAfter: 0, line: 200 }),
    wPara(
      [
        {
          text: 'Xin gửi kèm cam kết của nhà đầu tư nước ngoài theo quy định tại Điều 7 Nghị định 296/2026/NĐ-CP ngày 23/7/2026 của Chính phủ sửa đổi, bổ sung một số điều của Nghị định số 168/2025/NĐ-CP ngày 30/6/2025 của Chính phủ về đăng ký doanh nghiệp tại Phụ lục kèm theo Giấy đề nghị này',
          size: 26,
        },
        { text: '14', superscript: true, size: 26 },
        { text: '.', size: 26 },
      ],
      { align: 'both', spaceBefore: 20, spaceAfter: 40 }
    ),
    wPara([{ text: '{/co_von_nuoc_ngoai}', size: 24 }], { spaceBefore: 0, spaceAfter: 0, line: 200 }),
    wPara([{ text: 'Tôi cam kết:', size: 26 }], { spaceBefore: 25, spaceAfter: 25 }),
    wPara(
      [
        {
          text: '- Là người có đầy đủ quyền và nghĩa vụ thực hiện thủ tục đăng ký doanh nghiệp theo quy định của pháp luật và Điều lệ công ty;',
          size: 26,
        },
      ],
      { align: 'both', spaceBefore: 18, spaceAfter: 25 }
    ),
    wPara(
      [
        {
          text: '- Trụ sở chính thuộc quyền sử dụng hợp pháp của công ty và được sử dụng đúng mục đích theo quy định của pháp luật;',
          size: 26,
        },
      ],
      { align: 'both', spaceBefore: 18, spaceAfter: 25 }
    ),
    wPara(
      [
        {
          text: '- Chịu trách nhiệm trước pháp luật về tính hợp pháp, chính xác và trung thực của nội dung đăng ký doanh nghiệp trên.',
          size: 26,
        },
      ],
      { align: 'both', spaceBefore: 18, spaceAfter: 100 }
    ),

    // Khối ký tên căn phải
    buildTableXml(
      [3500, 5968],
      [
        `<w:tr><w:trPr><w:cantSplit/></w:trPr>${wCell({
          width: 3500,
          contentXml: wPara([''], { spaceBefore: 0, spaceAfter: 0 }),
        })}${wCell({
          width: 5968,
          vAlign: 'top',
          contentXml: [
            wPara(
              [
                {
                  text: 'NGƯỜI ĐẠI DIỆN THEO PHÁP LUẬT/',
                  bold: true,
                  size: 25,
                },
              ],
              { align: 'center', spaceBefore: 15, spaceAfter: 10, line: 240 }
            ),
            wPara(
              [
                {
                  text: 'CHỦ TỊCH CÔNG TY/CHỦ TỊCH HỘI ĐỒNG',
                  bold: true,
                  size: 25,
                },
              ],
              { align: 'center', spaceBefore: 0, spaceAfter: 10, line: 240 }
            ),
            wPara(
              [
                {
                  text: 'THÀNH VIÊN CỦA CÔNG TY',
                  bold: true,
                  size: 25,
                },
              ],
              { align: 'center', spaceBefore: 0, spaceAfter: 15, line: 240 }
            ),
            wPara(
              [
                { text: '(Ký và ghi họ tên)', italic: true, size: 25 },
                { text: '15', superscript: true, size: 25 },
              ],
              {
                align: 'center',
                spaceBefore: 0,
                spaceAfter: 1500,
                line: 240,
              }
            ),
            wPara([{ text: '{{ndd_ho_ten_hoa}}', bold: true, size: 26 }], {
              align: 'center',
              spaceBefore: 0,
              spaceAfter: 40,
              line: 250,
            }),
          ].join(''),
        })}</w:tr>`,
      ],
      { bordered: false, cellPadLR: 0, cellPadTB: 0 }
    ),

    // ==================== CHÚ THÍCH NGUYÊN VĂN (1–15) ====================
    wPara([{ text: '_______________________', size: 22 }], {
      spaceBefore: 160,
      spaceAfter: 40,
      line: 220,
    }),
    wPara(
      [
        { text: '1', superscript: true, size: 22 },
        {
          text: ' Trường hợp Tòa án hoặc Trọng tài chỉ định người thực hiện thủ tục đăng ký doanh nghiệp thì người được chỉ định kê khai thông tin vào phần này.',
          size: 22,
        },
      ],
      { align: 'both', spaceBefore: 15, spaceAfter: 20, line: 225 }
    ),
    wPara(
      [
        { text: '2', superscript: true, size: 22 },
        {
          text: ' Trường hợp đăng ký chuyển đổi loại hình doanh nghiệp đồng thời đăng ký thay đổi người đại diện theo pháp luật thì Chủ tịch công ty/Chủ tịch Hội đồng thành viên của công ty sau chuyển đổi kê khai thông tin vào phần này.',
          size: 22,
        },
      ],
      { align: 'both', spaceBefore: 15, spaceAfter: 20, line: 225 }
    ),
    wPara(
      [
        { text: '3', superscript: true, size: 22 },
        {
          text: ' Trường hợp đăng ký thành lập công ty TNHH một thành viên trên cơ sở chuyển đổi từ cơ sở bảo trợ xã hội/quỹ xã hội/quỹ từ thiện qua mạng thông tin điện tử thì người nộp hồ sơ scan Giấy chứng nhận đăng ký thành lập (đối với cơ sở bảo trợ xã hội)/Giấy phép thành lập và công nhận điều lệ quỹ (đối với quỹ xã hội/quỹ từ thiện) trong hồ sơ đăng ký doanh nghiệp qua mạng thông tin điện tử và nộp bản chính Giấy này tới Cơ quan đăng ký kinh doanh cấp tỉnh để được cấp Giấy chứng nhận đăng ký doanh nghiệp theo quy định tại khoản 7 Điều 28 Nghị định số 168/2025/NĐ-CP ngày 30/6/2025 của Chính phủ về đăng ký doanh nghiệp.',
          size: 22,
        },
      ],
      { align: 'both', spaceBefore: 15, spaceAfter: 20, line: 225 }
    ),
    wPara(
      [
        { text: '4', superscript: true, size: 22 },
        {
          text: ' Kê khai trong trường hợp có nhà đầu tư nước ngoài góp vốn, mua cổ phần, phần vốn góp vào doanh nghiệp dẫn đến thay đổi nội dung đăng ký doanh nghiệp.',
          size: 22,
        },
      ],
      { align: 'both', spaceBefore: 15, spaceAfter: 20, line: 225 }
    ),
    wPara(
      [
        { text: '5', superscript: true, size: 22 },
        {
          text: ' Nếu cột số 5 kê khai Số định danh cá nhân thì không phải kê khai các cột số 6, 7.',
          size: 22,
        },
      ],
      { align: 'both', spaceBefore: 15, spaceAfter: 20, line: 225 }
    ),
    wPara(
      [
        { text: '6', superscript: true, size: 22 },
        {
          text: ' Không phải kê khai phần này đối với trường hợp kê khai người đại diện theo pháp luật.',
          size: 22,
        },
      ],
      { align: 'both', spaceBefore: 15, spaceAfter: 20, line: 225 }
    ),
    wPara(
      [
        { text: '7', superscript: true, size: 22 },
        {
          text: ' Tỷ lệ % của phần vốn góp được ủy quyền đại diện trên tổng số vốn góp của thành viên đó tại doanh nghiệp.',
          size: 22,
        },
      ],
      { align: 'both', spaceBefore: 15, spaceAfter: 20, line: 225 }
    ),
    wPara(
      [
        { text: '8', superscript: true, size: 22 },
        { text: ' Người được kê khai thông tin ký trực tiếp vào phần này.', size: 22 },
      ],
      { align: 'both', spaceBefore: 15, spaceAfter: 20, line: 225 }
    ),
    wPara(
      [
        { text: '9', superscript: true, size: 22 },
        {
          text: ' Ghi thông tin của tất cả người đại diện theo pháp luật trong trường hợp công ty có nhiều hơn 01 người đại diện theo pháp luật.',
          size: 22,
        },
      ],
      { align: 'both', spaceBefore: 15, spaceAfter: 20, line: 225 }
    ),
    wPara(
      [
        { text: '10', superscript: true, size: 22 },
        {
          text: ' Trường hợp doanh nghiệp được cấp Giấy chứng nhận đăng ký doanh nghiệp sau ngày bắt đầu hoạt động đã kê khai thì ngày bắt đầu hoạt động là ngày doanh nghiệp được cấp Giấy chứng nhận đăng ký doanh nghiệp.',
          size: 22,
        },
      ],
      { align: 'both', spaceBefore: 15, spaceAfter: 20, line: 225 }
    ),
    wPara(
      [
        { text: '11', superscript: true, size: 22 },
        {
          text: ' - Trường hợp niên độ kế toán theo năm dương lịch thì ghi từ ngày 01/01 đến ngày 31/12.',
          size: 22,
        },
      ],
      { align: 'both', spaceBefore: 15, spaceAfter: 12, line: 225 }
    ),
    wPara(
      [
        {
          text: '- Trường hợp niên độ kế toán theo năm tài chính khác năm dương lịch thì ghi ngày, tháng bắt đầu niên độ kế toán là ngày đầu tiên của quý; ngày, tháng kết thúc niên độ kế toán là ngày cuối cùng của quý.',
          size: 22,
        },
      ],
      { align: 'both', spaceBefore: 8, spaceAfter: 12, line: 225 }
    ),
    wPara(
      [
        {
          text: '- Tổng thời gian từ ngày bắt đầu đến ngày kết thúc niên độ kế toán phải đủ 12 tháng hoặc 4 quý liên tiếp.',
          size: 22,
        },
      ],
      { align: 'both', spaceBefore: 8, spaceAfter: 20, line: 225 }
    ),
    wPara(
      [
        { text: '12', superscript: true, size: 22 },
        {
          text: ' Chỉ kê khai trong trường hợp thành lập mới. Doanh nghiệp căn cứ vào quy định của pháp luật về thuế giá trị gia tăng và dự kiến hoạt động kinh doanh của doanh nghiệp để xác định 01 trong 04 phương pháp tính thuế giá trị gia tăng tại chỉ tiêu này, trừ trường hợp doanh nghiệp mua bán, chế tác vàng, bạc, đá quý có thể chọn thêm phương pháp trực tiếp trên GTGT ngoài các phương pháp khác (',
          size: 22,
        },
        { text: 'nếu có', italic: true, size: 22 },
        { text: ').', size: 22 },
      ],
      { align: 'both', spaceBefore: 15, spaceAfter: 20, line: 225 }
    ),
    wPara(
      [
        { text: '13', superscript: true, size: 22 },
        {
          text: ' Không kê khai trong trường hợp thành lập doanh nghiệp trên cơ sở chuyển đổi loại hình doanh nghiệp.',
          size: 22,
        },
      ],
      { align: 'both', spaceBefore: 15, spaceAfter: 20, line: 225 }
    ),
    wPara(
      [
        { text: '14', superscript: true, size: 22 },
        {
          text: ' Doanh nghiệp chỉ ghi nội dung này và gửi phụ lục kèm theo trong trường hợp doanh nghiệp là tổ chức kinh tế thực hiện dự án do nhà đầu tư nước ngoài thành lập trước khi thực hiện thủ tục cấp, điều chỉnh Giấy chứng nhận đầu tư theo quy định của pháp luật về đầu tư.',
          size: 22,
        },
      ],
      { align: 'both', spaceBefore: 15, spaceAfter: 20, line: 225 }
    ),
    wPara(
      [
        { text: '15', superscript: true, size: 22 },
        { text: ' - Người đại diện theo pháp luật của doanh nghiệp ký trực tiếp vào phần này.', size: 22 },
      ],
      { align: 'both', spaceBefore: 15, spaceAfter: 12, line: 225 }
    ),
    wPara(
      [
        {
          text: '- Trường hợp đăng ký chuyển đổi loại hình doanh nghiệp đồng thời đăng ký thay đổi người đại diện theo pháp luật thì Chủ tịch công ty/Chủ tịch Hội đồng thành viên của công ty sau chuyển đổi ký trực tiếp vào phần này.',
          size: 22,
        },
      ],
      { align: 'both', spaceBefore: 8, spaceAfter: 35, line: 225 }
    ),

    // ==================== PHỤ LỤC: CAM KẾT NHÀ ĐẦU TƯ NƯỚC NGOÀI (TỰ ĐỘNG HIỂN THỊ KHI CÓ VỐN NGOẠI) ====================
    wPara([{ text: '{#co_von_nuoc_ngoai}', size: 24 }], { spaceBefore: 0, spaceAfter: 0, line: 200 }),
    wPara([{ text: 'Phụ lục', bold: true, size: 26 }], {
      align: 'center',
      spaceBefore: 0,
      spaceAfter: 15,
      pageBreakBefore: true,
    }),
    wPara(
      [
        { text: '(Kèm theo giấy đề nghị đăng ký doanh nghiệp {{ten_cong_ty_hoa}}', italic: true, size: 25 },
        { text: '1', italic: true, superscript: true, size: 25 },
        { text: ')', italic: true, size: 25 },
      ],
      {
        align: 'center',
        spaceBefore: 0,
        spaceAfter: 50,
      }
    ),
    wPara([{ text: 'CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM', bold: true, size: 26 }], {
      align: 'center',
      spaceBefore: 0,
      spaceAfter: 20,
      line: 240,
    }),
    wPara([{ text: 'Độc lập - Tự do - Hạnh phúc', bold: true, size: 26 }], {
      align: 'center',
      spaceBefore: 0,
      spaceAfter: 10,
      line: 240,
    }),
    wPara([{ text: '---------------', bold: true, size: 24 }], {
      align: 'center',
      spaceBefore: 0,
      spaceAfter: 45,
      line: 220,
    }),
    wPara([{ text: '{{noi_ky}}, {{ngay_ky|date}}', italic: true, size: 26 }], {
      align: 'right',
      spaceBefore: 10,
      spaceAfter: 70,
    }),
    wPara([{ text: 'CAM KẾT', bold: true, size: 28 }], {
      align: 'center',
      spaceBefore: 15,
      spaceAfter: 20,
    }),
    wPara(
      [
        {
          text: 'Về việc đáp ứng điều kiện tiếp cận thị trường đối với nhà đầu tư nước ngoài theo quy định của pháp luật',
          bold: true,
          size: 26,
        },
      ],
      { align: 'center', spaceBefore: 0, spaceAfter: 70, line: 255 }
    ),
    wPara(
      [
        { text: 'Kính gửi: ', size: 26 },
        { text: '{{co_quan_tiep_nhan}}', size: 26 },
      ],
      { align: 'center', spaceBefore: 20, spaceAfter: 60 }
    ),
    wPara([{ text: 'Nhà đầu tư nước ngoài có thông tin dưới đây:', size: 26 }], {
      spaceBefore: 25,
      spaceAfter: 30,
    }),
    wPara([{ text: '(Trường hợp chủ sở hữu là cá nhân thì kê khai:)', italic: true, size: 25 }], {
      spaceBefore: 20,
      spaceAfter: 25,
    }),
    wPara(
      [
        { text: 'Họ, chữ đệm và tên (', size: 26 },
        { text: 'ghi bằng chữ in hoa', italic: true, size: 26 },
        { text: '): ', size: 26 },
        { text: '{{m2_cn_ho_ten_hoa}}', bold: true, size: 26 },
      ],
      { spaceBefore: 18, spaceAfter: 28 }
    ),
    wPara(
      [
        {
          text: 'Số định danh cá nhân: {{m2_cn_so_dinh_danh}}/ Số Hộ chiếu nước ngoài hoặc giấy tờ có giá trị thay thế Hộ chiếu nước ngoài: ............ Ngày cấp: {{m2_cn_ngay_cap}} Nơi cấp: {{m2_cn_noi_cap}}',
          size: 26,
        },
      ],
      { align: 'both', spaceBefore: 18, spaceAfter: 40 }
    ),
    wPara([{ text: '(Trường hợp chủ sở hữu là tổ chức thì kê khai:)', italic: true, size: 25 }], {
      spaceBefore: 20,
      spaceAfter: 25,
    }),
    wPara(
      [
        { text: 'Tên tổ chức (', size: 26 },
        { text: 'ghi bằng chữ in hoa', italic: true, size: 26 },
        { text: '): ', size: 26 },
        { text: '{{m2_tc_ten_hoa}}', bold: true, size: 26 },
      ],
      { spaceBefore: 18, spaceAfter: 28 }
    ),
    wPara([{ text: 'Mã số doanh nghiệp/Số Quyết định thành lập: {{m2_tc_ma_so}}', size: 26 }], {
      spaceBefore: 18,
      spaceAfter: 28,
    }),
    wPara(
      [
        {
          text: 'Số định danh cá nhân: {{m2_tc_ndd_so_dinh_danh}}/ Số Hộ chiếu nước ngoài hoặc giấy tờ có giá trị thay thế Hộ chiếu nước ngoài: ............ Ngày cấp: {{m2_tc_ndd_ngay_cap}} Nơi cấp: {{m2_tc_ndd_noi_cap}}',
          size: 26,
        },
      ],
      { align: 'both', spaceBefore: 18, spaceAfter: 45 }
    ),
    wPara(
      [
        {
          text: 'Cam kết đáp ứng điều kiện tiếp cận thị trường đối với nhà đầu tư nước ngoài theo quy định của pháp luật khi thực hiện thủ tục thành lập ',
          size: 26,
        },
        { text: '{{ten_cong_ty_hoa}}', bold: true, size: 26 },
        { text: '2', superscript: true, size: 26 },
        {
          text: ' và hoàn toàn chịu trách nhiệm trước pháp luật về tính hợp pháp, chính xác và trung thực của nội dung Cam kết này.',
          size: 26,
        },
      ],
      { align: 'both', spaceBefore: 20, spaceAfter: 90 }
    ),
    buildTableXml(
      [4200, 5268],
      [
        `<w:tr><w:trPr><w:cantSplit/></w:trPr>${wCell({
          width: 4200,
          contentXml: wPara([''], { spaceBefore: 0, spaceAfter: 0 }),
        })}${wCell({
          width: 5268,
          vAlign: 'top',
          contentXml: [
            wPara([{ text: 'NHÀ ĐẦU TƯ NƯỚC NGOÀI', bold: true, size: 26 }], {
              align: 'center',
              spaceBefore: 15,
              spaceAfter: 15,
              line: 245,
            }),
            wPara(
              [
                { text: '(Ký và ghi rõ họ tên)', italic: true, size: 25 },
                { text: '3', superscript: true, size: 25 },
              ],
              {
                align: 'center',
                spaceBefore: 0,
                spaceAfter: 1400,
                line: 245,
              }
            ),
            wPara([{ text: '{{csh1tv_ho_ten_hoa}}', bold: true, size: 26 }], {
              align: 'center',
              spaceBefore: 0,
              spaceAfter: 40,
              line: 245,
            }),
          ].join(''),
        })}</w:tr>`,
      ],
      { bordered: false, cellPadLR: 0, cellPadTB: 0 }
    ),
    wPara([{ text: '_______________________', size: 22 }], {
      spaceBefore: 120,
      spaceAfter: 30,
      line: 220,
    }),
    wPara(
      [
        { text: '1,2', superscript: true, size: 22 },
        { text: ' Ghi tên doanh nghiệp dự kiến thành lập;', size: 22 },
      ],
      { align: 'both', spaceBefore: 15, spaceAfter: 18, line: 225 }
    ),
    wPara(
      [
        { text: '3', superscript: true, size: 22 },
        {
          text: ' Nhà đầu tư nước ngoài là cá nhân hoặc người đại diện theo pháp luật của nhà đầu tư nước ngoài là tổ chức ký trực tiếp vào phần này.',
          size: 22,
        },
      ],
      { align: 'both', spaceBefore: 15, spaceAfter: 35, line: 225 }
    ),
    wPara([{ text: '{/co_von_nuoc_ngoai}', size: 24 }], { spaceBefore: 0, spaceAfter: 0, line: 200 })
  );

  return buildPortraitDocxWithPageNumbers(blocks.join(''));
}

export const MAU_2_TNHH_1TV_TEMPLATE_ID = 'tpl_stc_mau2_tnhh_1tv';

/**
 * Tạo đối tượng BieuMauWord hoàn chỉnh để nạp 1 chạm vào Kho biểu mẫu Cloud (Sở Tài chính)
 */
export function createMau2DangKyTnhh1tvTemplate(): BieuMauWord {
  const buffer = buildMau2DangKyTnhh1tvDocxBuffer();
  const inspected = inspectDocxTemplate(buffer);
  const now = new Date().toISOString();

  return {
    id: MAU_2_TNHH_1TV_TEMPLATE_ID,
    ten_bieu_mau: 'Mẫu số 2 - Giấy đề nghị đăng ký Công ty TNHH một thành viên',
    the_loai: 'SO_TAI_CHINH',
    nhom: 'GIAY_DE_NGHI',
    hau_to_file: 'MauSo2_DangKyTNHH1TV',
    ap_dung_loai_hinh: ['TNHH_1TV'],
    ap_dung_nghiep_vu: ['THANH_LAP_MOI'],
    can_cu_phap_ly: 'Thông tư 68/2025/TT-BTC, NĐ 168/2025/NĐ-CP & NĐ 296/2026/NĐ-CP',
    phien_ban: 'v1.0',
    ngay_ap_dung: now.slice(0, 10),
    trang_thai: 'HIEU_LUC',
    la_mau_mac_dinh: false,
    nguon_luu: 'CLOUD',
    ten_file_goc: 'Mau_so_2_Dang_ky_Cong_ty_TNHH_1TV.docx',
    kich_thuoc_bytes: buffer.byteLength,
    ngay_tai_len: now,
    truong_phat_hien: inspected.truong_phat_hien,
    vong_lap_phat_hien: inspected.vong_lap_phat_hien,
    file_data: buffer,
  };
}

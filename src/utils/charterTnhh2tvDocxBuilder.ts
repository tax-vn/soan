/**
 * Trình tạo file Word mẫu (.docx) chuẩn OOXML khổ A4 dọc (Portrait)
 * cho ĐIỀU LỆ CÔNG TY TRÁCH NHIỆM HỮU HẠN HAI THÀNH VIÊN TRỞ LÊN
 * (Nhóm Hồ sơ Sở Tài chính — 6 Chương, 29 Điều, căn cứ Luật Doanh nghiệp 2020 & Luật số 76/2025/QH15).
 *
 * Gồm đầy đủ 3 bảng chuẩn gộp ô:
 *  - Bảng 1 (Trang đầu): Danh sách thành viên sáng lập (7 cột, gộp cột 5-6 Giấy tờ pháp lý).
 *  - Bảng 2 (Điều 4): Danh mục ngành, nghề kinh doanh (4 cột, hỗ trợ dòng chi tiết in nghiêng).
 *  - Bảng 3 (Điều 7): Bảng cơ cấu vốn góp (9 cột, header 3 tầng Vốn góp triệu đồng + dòng Tổng số).
 * Kèm khung thông tin Người đại diện theo pháp luật (Điều 6), Cơ cấu quản lý (Điều 12) và khu vực chữ ký thành viên (Điều 29).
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
  size?: number; // half-points (22 = 11pt, 24 = 12pt, 26 = 13pt, 28 = 14pt, 32 = 16pt)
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
  const before = opts?.spaceBefore ?? 60;
  const after = opts?.spaceAfter ?? 60;
  const line = opts?.line ?? 276;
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
    spaceBefore: 40,
    spaceAfter: 60,
    line: 276,
    ...opts,
  });
}

function subItemPara(text: string): string {
  return wPara([{ text, size: 26 }], {
    align: 'both',
    firstLine: 567,
    leftIndent: 280,
    spaceBefore: 30,
    spaceAfter: 50,
    line: 276,
  });
}

function chapterHeading(chapterNum: string, title: string): string {
  return [
    wPara([{ text: chapterNum, bold: true, size: 26 }], {
      align: 'center',
      spaceBefore: 220,
      spaceAfter: 40,
      keepNext: true,
    }),
    wPara([{ text: title, bold: true, size: 26 }], {
      align: 'center',
      spaceBefore: 0,
      spaceAfter: 120,
      keepNext: true,
    }),
  ].join('');
}

function articleHeading(title: string): string {
  return wPara([{ text: title, bold: true, size: 26 }], {
    align: 'left',
    firstLine: 567,
    spaceBefore: 140,
    spaceAfter: 60,
    keepNext: true,
  });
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
        <w:top w:w="55" w:type="dxa"/>
        <w:left w:w="55" w:type="dxa"/>
        <w:bottom w:w="55" w:type="dxa"/>
        <w:right w:w="55" w:type="dxa"/>
      </w:tblCellMar>
      <w:tblLayout w:type="fixed"/>
    </w:tblPr>
    ${tblGrid}
    ${rowsXml.join('')}
  </w:tbl>`;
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
  // Chiều rộng khả dụng: 11906 - 1418 - 1020 = 9468 dxa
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

/** Bảng 1 (Trang đầu): Danh sách thành viên sáng lập 7 cột (tổng 9468 dxa) */
function buildFoundingMembersTable(): string {
  const cols = [580, 1420, 1140, 880, 1660, 1740, 2048]; // sum = 9468
  const hCell = (text: string, width: number, extra?: Partial<CellSpec>) =>
    wCell({
      width,
      vAlign: 'center',
      contentXml: wPara([{ text, size: 22 }], {
        align: 'center',
        spaceBefore: 30,
        spaceAfter: 30,
        line: 230,
      }),
      ...extra,
    });

  const row1 = `<w:tr><w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>${[
    hCell('STT', cols[0], { vMerge: 'restart', noWrap: true }),
    hCell('Tên thành viên', cols[1], { vMerge: 'restart' }),
    hCell('Ngày, tháng, năm sinh đối với thành viên là cá nhân', cols[2], { vMerge: 'restart' }),
    hCell('Quốc tịch', cols[3], { vMerge: 'restart' }),
    hCell('Loại giấy tờ, số, ngày cấp, cơ quan cấp Giấy tờ pháp lý của cá nhân', cols[4] + cols[5], {
      gridSpan: 2,
    }),
    hCell('Địa chỉ liên lạc', cols[6], { vMerge: 'restart' }),
  ].join('')}</w:tr>`;

  const row2 = `<w:tr><w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>${[
    wCell({ width: cols[0], vMerge: 'continue' }),
    wCell({ width: cols[1], vMerge: 'continue' }),
    wCell({ width: cols[2], vMerge: 'continue' }),
    wCell({ width: cols[3], vMerge: 'continue' }),
    hCell('Số', cols[4]),
    hCell('Ngày, nơi cấp', cols[5]),
    wCell({ width: cols[6], vMerge: 'continue' }),
  ].join('')}</w:tr>`;

  const rowNum = `<w:tr><w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>${cols
    .map((w, idx) =>
      wCell({
        width: w,
        contentXml: wPara([{ text: `(${idx + 1})`, size: 21 }], {
          align: 'center',
          spaceBefore: 20,
          spaceAfter: 20,
          line: 220,
        }),
      })
    )
    .join('')}</w:tr>`;

  const dataTags = [
    '{#thanh_vien}{{stt}}',
    '{{ho_ten_hoa}}',
    '{{ngay_sinh}}',
    '{{quoc_tich}}',
    '{{so_dinh_danh}}',
    '{{ngay_noi_cap_nhieu_dong}}',
    '{{dia_chi_lien_lac}}{/thanh_vien}',
  ];

  const rowData = `<w:tr><w:trPr><w:cantSplit/></w:trPr>${dataTags
    .map((tag, idx) =>
      wCell({
        width: cols[idx],
        vAlign: 'center',
        noWrap: idx === 0 || idx === 4,
        contentXml: wPara([{ text: tag, size: 22 }], {
          align: 'center',
          spaceBefore: 40,
          spaceAfter: 40,
          line: 240,
        }),
      })
    )
    .join('')}</w:tr>`;

  return buildBorderedTableXml(cols, [row1, row2, rowNum, rowData]);
}

/** Bảng 2 (Điều 4): Ngành, nghề kinh doanh 4 cột (tổng 9468 dxa) */
function buildBusinessLinesTable(): string {
  const cols = [620, 6288, 920, 1640]; // sum = 9468

  const headerRow = `<w:tr><w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>${[
    wCell({
      width: cols[0],
      contentXml: wPara([{ text: 'STT', size: 22 }], { align: 'center', spaceBefore: 30, spaceAfter: 30, line: 230 }),
    }),
    wCell({
      width: cols[1],
      contentXml: wPara([{ text: 'Tên ngành', size: 22 }], { align: 'center', spaceBefore: 30, spaceAfter: 30, line: 230 }),
    }),
    wCell({
      width: cols[2],
      contentXml: wPara([{ text: 'Mã ngành', size: 22 }], { align: 'center', spaceBefore: 30, spaceAfter: 30, line: 230 }),
    }),
    wCell({
      width: cols[3],
      contentXml: wPara(
        [{ text: 'Ngành, nghề kinh doanh chính (đánh dấu X để chọn một trong các ngành, nghề đã kê khai)', size: 21 }],
        { align: 'center', spaceBefore: 30, spaceAfter: 30, line: 230 }
      ),
    }),
  ].join('')}</w:tr>`;

  const nameCellXml = [
    wPara([{ text: '{{ten_nganh}}', size: 22 }], { align: 'left', spaceBefore: 20, spaceAfter: 20, line: 235 }),
    wPara([{ text: '{#co_chi_tiet}', size: 22 }], { align: 'left', spaceBefore: 0, spaceAfter: 0, line: 220 }),
    wPara([{ text: '{{chi_tiet_dieu_le}}', italic: true, size: 22 }], { align: 'left', spaceBefore: 0, spaceAfter: 20, line: 235 }),
    wPara([{ text: '{/co_chi_tiet}', size: 22 }], { align: 'left', spaceBefore: 0, spaceAfter: 0, line: 220 }),
  ].join('');

  const dataRow = `<w:tr><w:trPr><w:cantSplit/></w:trPr>${[
    wCell({
      width: cols[0],
      vAlign: 'center',
      contentXml: wPara([{ text: '{#nganh_nghe}{{stt}}', size: 22 }], { align: 'center', spaceBefore: 25, spaceAfter: 25, line: 235 }),
    }),
    wCell({
      width: cols[1],
      vAlign: 'center',
      contentXml: nameCellXml,
    }),
    wCell({
      width: cols[2],
      vAlign: 'center',
      contentXml: wPara([{ text: '{{ma_nganh}}', size: 22 }], { align: 'center', spaceBefore: 25, spaceAfter: 25, line: 235 }),
    }),
    wCell({
      width: cols[3],
      vAlign: 'center',
      contentXml: wPara([{ text: '{{dau_nganh_chinh}}{/nganh_nghe}', size: 22 }], { align: 'center', spaceBefore: 25, spaceAfter: 25, line: 235 }),
    }),
  ].join('')}</w:tr>`;

  return buildBorderedTableXml(cols, [headerRow, dataRow]);
}

/** Bảng 3 (Điều 7): Bảng cơ cấu vốn góp 9 cột, header 3 tầng + dòng Tổng số (tổng 9468 dxa) */
function buildCapitalContributionTable(): string {
  const cols = [540, 1780, 920, 920, 820, 740, 1348, 1080, 1320]; // sum = 9468
  const hCell = (text: string, width: number, opts?: { bold?: boolean; gridSpan?: number; vMerge?: 'restart' | 'continue'; size?: number }) =>
    wCell({
      width,
      gridSpan: opts?.gridSpan,
      vMerge: opts?.vMerge,
      vAlign: 'center',
      contentXml: wPara([{ text, bold: opts?.bold, size: opts?.size ?? 22 }], {
        align: 'center',
        spaceBefore: 25,
        spaceAfter: 25,
        line: 230,
      }),
    });

  const row1 = `<w:tr><w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>${[
    hCell('Số TT', cols[0], { bold: true, vMerge: 'restart' }),
    hCell('Tên thành viên góp vốn', cols[1], { bold: true, vMerge: 'restart' }),
    hCell('VỐN GÓP (triệu đồng)', cols[2] + cols[3] + cols[4] + cols[5] + cols[6], {
      bold: true,
      gridSpan: 5,
    }),
    hCell('Tỉ lệ phần vốn góp (%)', cols[7], { bold: true, vMerge: 'restart' }),
    hCell('Thời điểm góp vốn', cols[8], { bold: true, vMerge: 'restart' }),
  ].join('')}</w:tr>`;

  const row2 = `<w:tr><w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>${[
    wCell({ width: cols[0], vMerge: 'continue' }),
    wCell({ width: cols[1], vMerge: 'continue' }),
    hCell('Tổng số', cols[2], { vMerge: 'restart', size: 21 }),
    hCell('Chia ra trong đó', cols[3] + cols[4] + cols[5] + cols[6], { gridSpan: 4, size: 21 }),
    wCell({ width: cols[7], vMerge: 'continue' }),
    wCell({ width: cols[8], vMerge: 'continue' }),
  ].join('')}</w:tr>`;

  const row3 = `<w:tr><w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>${[
    wCell({ width: cols[0], vMerge: 'continue' }),
    wCell({ width: cols[1], vMerge: 'continue' }),
    wCell({ width: cols[2], vMerge: 'continue' }),
    hCell('Tiền VN', cols[3], { size: 21 }),
    hCell('Ngoại tệ', cols[4], { size: 21 }),
    hCell('Vàng', cols[5], { size: 21 }),
    hCell('Tài sản khác (ghi rõ trị giá)', cols[6], { size: 21 }),
    wCell({ width: cols[7], vMerge: 'continue' }),
    wCell({ width: cols[8], vMerge: 'continue' }),
  ].join('')}</w:tr>`;

  const dataTags = [
    '{#thanh_vien}{{stt}}',
    '{{ho_ten_hoa}}',
    '{{so_von_gop_trieu}}',
    '{{von_tien_vn_trieu}}',
    '{{von_ngoai_te_trieu}}',
    '{{von_vang_trieu}}',
    '{{von_tai_san_khac_trieu}}',
    '{{ty_le_gop_von_so}}',
    '{{thoi_han_gop_ngan}}{/thanh_vien}',
  ];

  const dataRow = `<w:tr><w:trPr><w:cantSplit/></w:trPr>${dataTags
    .map((tag, idx) =>
      wCell({
        width: cols[idx],
        vAlign: 'center',
        contentXml: wPara([{ text: tag, size: 22 }], {
          align: 'center',
          spaceBefore: 35,
          spaceAfter: 35,
          line: 235,
        }),
      })
    )
    .join('')}</w:tr>`;

  const totalValues = [
    '',
    'Tổng số:',
    '{{von_dieu_le_trieu}}',
    '{{tong_von_tien_vn_trieu}}',
    '{{tong_von_ngoai_te_trieu}}',
    '{{tong_von_vang_trieu}}',
    '{{tong_von_tai_san_khac_trieu}}',
    '{{ty_le_von_tong}}',
    '',
  ];

  const totalRow = `<w:tr><w:trPr><w:cantSplit/></w:trPr>${totalValues
    .map((val, idx) =>
      wCell({
        width: cols[idx],
        vAlign: 'center',
        contentXml: wPara([{ text: val, size: 22 }], {
          align: 'center',
          spaceBefore: 35,
          spaceAfter: 35,
          line: 235,
        }),
      })
    )
    .join('')}</w:tr>`;

  return buildBorderedTableXml(cols, [row1, row2, row3, dataRow, totalRow]);
}

function buildPreambleAndChapter1(): string {
  return [
    // Quốc hiệu, Tiêu ngữ, Tiêu đề Điều lệ
    wPara([{ text: 'CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM', bold: true, size: 26 }], {
      align: 'center',
      spaceBefore: 0,
      spaceAfter: 30,
    }),
    wPara([{ text: 'Độc lập – Tự do – Hạnh phúc', bold: true, underline: true, size: 26 }], {
      align: 'center',
      spaceBefore: 0,
      spaceAfter: 240,
    }),
    wPara([{ text: 'ĐIỀU LỆ', bold: true, size: 32 }], {
      align: 'center',
      spaceBefore: 40,
      spaceAfter: 160,
    }),
    wPara([{ text: '{{ten_cong_ty_hoa}}', bold: true, size: 28 }], {
      align: 'center',
      spaceBefore: 0,
      spaceAfter: 160,
    }),
    wPara([{ text: 'Chúng tôi, gồm những thành viên có tên như sau:', size: 26 }], {
      align: 'left',
      firstLine: 567,
      spaceBefore: 40,
      spaceAfter: 100,
    }),
    buildFoundingMembersTable(),
    wPara(
      [
        {
          text: 'Cùng đồng ý và ký tên chấp thuận dưới đây thành lập {{ten_cong_ty_hoa}} (sau đây gọi tắt là Công ty) hoạt động tuân theo Luật Doanh nghiệp số 59/2020/QH14 thông qua ngày 17/06/2020, Luật số 76/2025/QH15 sửa đổi, bổ sung một số điều của Luật Doanh nghiệp và bản Điều lệ này với các chương, điều, khoản sau đây:',
          size: 26,
        },
      ],
      { align: 'center', spaceBefore: 160, spaceAfter: 160, line: 276 }
    ),

    // CHƯƠNG I
    chapterHeading('Chương I', 'ĐIỀU KHOẢN CHUNG'),

    articleHeading('Điều 1. Tư cách pháp nhân và Phạm vi trách nhiệm'),
    bodyPara(
      '1. Công ty có tư cách pháp nhân độc lập kể từ ngày được cấp Giấy chứng nhận đăng ký doanh nghiệp; tổ chức và hoạt động theo pháp luật Việt Nam, Giấy chứng nhận đăng ký doanh nghiệp, Điều lệ này cùng các giấy phép, chấp thuận cần thiết của cơ quan nhà nước có thẩm quyền.'
    ),
    bodyPara(
      '2. Mỗi thành viên chịu trách nhiệm đối với các khoản nợ và nghĩa vụ tài sản khác của Công ty trong giới hạn số vốn đã cam kết góp vào Công ty.'
    ),

    articleHeading('Điều 2. Tên doanh nghiệp'),
    wPara(
      [
        { text: 'Tên công ty viết bằng tiếng Việt ', size: 26 },
        { text: '(ghi bằng chữ in hoa)', italic: true, size: 26 },
        { text: ': {{ten_cong_ty_hoa}}', size: 26 },
      ],
      { align: 'left', spaceBefore: 40, spaceAfter: 40 }
    ),
    wPara(
      [
        { text: 'Tên công ty viết bằng tiếng nước ngoài ', size: 26 },
        { text: '(nếu có)', italic: true, size: 26 },
        { text: ': {{ten_nuoc_ngoai}}', size: 26 },
      ],
      { align: 'left', spaceBefore: 40, spaceAfter: 40 }
    ),
    wPara(
      [
        { text: 'Tên công ty viết tắt ', size: 26 },
        { text: '(nếu có)', italic: true, size: 26 },
        { text: ': {{ten_viet_tat}}', size: 26 },
      ],
      { align: 'left', spaceBefore: 40, spaceAfter: 60 }
    ),

    articleHeading('Điều 3. Trụ sở chính và địa chỉ chi nhánh, văn phòng đại diện'),
    wPara([{ text: 'Trụ sở chính của Công ty đặt tại: {{dia_chi_tru_so_day_du}}', size: 26 }], {
      align: 'left',
      spaceBefore: 40,
      spaceAfter: 50,
    }),
    wPara(
      [
        { text: 'Điện thoại: {{dien_thoai}}          Số Fax ', size: 26 },
        { text: '(nếu có)', italic: true, size: 26 },
        { text: ': {{fax}}', size: 26 },
      ],
      { align: 'left', spaceBefore: 40, spaceAfter: 50 }
    ),
    wPara(
      [
        { text: 'Thư điện tử ', size: 26 },
        { text: '(nếu có)', italic: true, size: 26 },
        { text: ': {{email}}          Website ', size: 26 },
        { text: '(nếu có)', italic: true, size: 26 },
        { text: ': {{website}}', size: 26 },
      ],
      { align: 'left', spaceBefore: 40, spaceAfter: 80 }
    ),

    articleHeading('Điều 4. Ngành, nghề kinh doanh'),
    buildBusinessLinesTable(),

    articleHeading('Điều 5. Thời hạn hoạt động'),
    bodyPara(
      '1. Thời hạn hoạt động của Công ty là: {{thoi_han_hoat_dong}} năm kể từ ngày được Cơ quan đăng ký kinh doanh cấp Giấy chứng nhận đăng ký doanh nghiệp.'
    ),
    bodyPara(
      '2. Công ty có thể gia hạn hoặc kết thúc hoạt động trước thời hạn theo nghị quyết, quyết định của Hội đồng thành viên hoặc theo quy định pháp luật hiện hành.'
    ),

    articleHeading('Điều 6. Người đại diện theo pháp luật'),
    bodyPara(
      '1. Số lượng người đại diện theo pháp luật: Công ty có {{so_luong_ndd_2so}} người là người đại diện theo pháp luật, chức danh: {{danh_sach_chuc_danh_ndd}}.'
    ),
    wPara([{ text: '{#nguoi_dai_dien}', size: 26 }], { align: 'left', spaceBefore: 0, spaceAfter: 0 }),
    wPara(
      [{ text: 'Họ và tên người đại diện theo pháp luật: Ông/bà {{ho_ten_hoa}}          Giới tính: {{gioi_tinh}}', size: 26 }],
      { align: 'left', spaceBefore: 40, spaceAfter: 40 }
    ),
    wPara(
      [{ text: 'Ngày, tháng, năm sinh: {{ngay_sinh}}          Dân tộc: {{dan_toc}}          Quốc tịch: {{quoc_tich}}', size: 26 }],
      { align: 'left', spaceBefore: 40, spaceAfter: 40 }
    ),
    wPara(
      [{ text: 'Số định danh cá nhân: {{so_dinh_danh}}          Ngày cấp: {{ngay_cap_giay_to}}', size: 26 }],
      { align: 'left', spaceBefore: 40, spaceAfter: 40 }
    ),
    wPara([{ text: 'Nơi cấp: {{noi_cap_giay_to}}', size: 26 }], {
      align: 'left',
      spaceBefore: 40,
      spaceAfter: 40,
    }),
    wPara([{ text: 'Địa chỉ liên lạc:', size: 26 }], {
      align: 'left',
      spaceBefore: 40,
      spaceAfter: 30,
    }),
    wPara(
      [{ text: 'Số nhà/phòng, ngách/hẻm, ngõ/kiệt, đường/phố/đại lộ, tổ/xóm/ấp/thôn: {{so_nha_duong_lien_lac}}', size: 26 }],
      { align: 'left', spaceBefore: 30, spaceAfter: 30 }
    ),
    wPara([{ text: 'Xã/Phường/Đặc khu: {{xa_phuong_lien_lac}}', size: 26 }], {
      align: 'left',
      spaceBefore: 30,
      spaceAfter: 30,
    }),
    wPara([{ text: 'Tỉnh/Thành phố trực thuộc trung ương: {{tinh_thanh_lien_lac}}', size: 26 }], {
      align: 'left',
      spaceBefore: 30,
      spaceAfter: 30,
    }),
    wPara([{ text: 'Quốc gia: {{quoc_gia_lien_lac}}', size: 26 }], {
      align: 'left',
      spaceBefore: 30,
      spaceAfter: 60,
    }),
    wPara([{ text: '{/nguoi_dai_dien}', size: 26 }], { align: 'left', spaceBefore: 0, spaceAfter: 0 }),
    bodyPara('2. Quyền và nghĩa vụ của người đại diện theo pháp luật:'),
    wPara(
      [{ text: 'Quyền và nghĩa vụ của người đại diện theo pháp luật được quy định cụ thể tại Điều 12 và Điều 15 của Điều lệ này.', size: 26 }],
      { align: 'both', spaceBefore: 30, spaceAfter: 60 }
    ),
    bodyPara('3. Trách nhiệm của người đại diện theo pháp luật của doanh nghiệp:'),
    subItemPara('a) Thực thi quyền và nghĩa vụ được giao một cách trung thực, cẩn trọng và tốt nhất nhằm bảo vệ lợi ích hợp pháp của Công ty;'),
    subItemPara('b) Trung thành với lợi ích của Công ty; không lợi dụng chức vụ, quyền hạn, thông tin, bí quyết, cơ hội kinh doanh hoặc tài sản của Công ty để trục lợi cá nhân hoặc phục vụ lợi ích tổ chức, cá nhân khác;'),
    subItemPara('c) Kê khai đầy đủ, kịp thời, chính xác cho Công ty về các doanh nghiệp mà bản thân hoặc người có liên quan làm chủ sở hữu, sở hữu cổ phần, phần vốn góp chi phối theo Luật Doanh nghiệp.'),
    bodyPara(
      'Người đại diện theo pháp luật chịu trách nhiệm cá nhân đối với thiệt hại phát sinh cho Công ty do vi phạm các trách nhiệm nêu tại khoản này.'
    ),
  ].join('');
}

function buildChapter2(): string {
  return [
    chapterHeading('Chương II', 'THÀNH VIÊN, VỐN ĐIỀU LỆ, QUYỀN VÀ NGHĨA VỤ CỦA THÀNH VIÊN'),

    articleHeading('Điều 7. Vốn điều lệ, phần vốn góp của thành viên công ty'),
    bodyPara('1. Vốn điều lệ, phần vốn góp, giá trị phần vốn góp của các thành viên và thời điểm góp vốn:'),
    wPara([{ text: 'Vốn điều lệ của công ty: {{von_dieu_le|number}} đồng', size: 26 }], {
      align: 'left',
      spaceBefore: 40,
      spaceAfter: 40,
    }),
    wPara([{ text: 'Ghi bằng chữ: {{von_dieu_le_chu}}', size: 26 }], {
      align: 'left',
      spaceBefore: 40,
      spaceAfter: 60,
    }),
    wPara([{ text: 'Bao gồm các phần vốn góp cụ thể như sau:', size: 26 }], {
      align: 'left',
      firstLine: 567,
      spaceBefore: 40,
      spaceAfter: 80,
    }),
    buildCapitalContributionTable(),
    bodyPara(
      'Vốn điều lệ có thể được điều chỉnh tăng hoặc giảm phù hợp với nhu cầu hoạt động sản xuất kinh doanh của Công ty theo quyết định của Hội đồng thành viên.',
      { spaceBefore: 100 }
    ),
    bodyPara(
      '2. Thành viên có nghĩa vụ góp đủ và đúng loại tài sản đã cam kết trong thời hạn 90 ngày kể từ ngày Công ty được cấp Giấy chứng nhận đăng ký doanh nghiệp (không tính thời gian vận chuyển, nhập khẩu hoặc làm thủ tục chuyển quyền sở hữu tài sản). Trong thời hạn này, thành viên hưởng quyền và nghĩa vụ tương ứng tỷ lệ vốn đã cam kết; việc góp bằng loại tài sản khác phải được trên 50% số thành viên còn lại chấp thuận.'
    ),
    bodyPara('3. Hết thời hạn góp vốn theo khoản 2 Điều này mà thành viên chưa góp hoặc chưa góp đủ thì xử lý như sau:'),
    subItemPara('a) Thành viên chưa góp vốn theo cam kết đương nhiên chấm dứt tư cách thành viên Công ty;'),
    subItemPara('b) Thành viên mới góp một phần chỉ có quyền tương ứng phần vốn đã góp thực tế;'),
    subItemPara('c) Phần vốn chưa góp được chào bán theo nghị quyết, quyết định của Hội đồng thành viên.'),
    bodyPara(
      '4. Trong vòng 30 ngày kể từ ngày cuối cùng phải góp đủ vốn, Công ty phải đăng ký điều chỉnh giảm vốn điều lệ và tỷ lệ vốn góp theo số vốn thực góp nếu còn phần vốn chưa góp đủ. Thành viên chưa góp đủ vẫn liên đới chịu trách nhiệm tương ứng phần vốn cam kết đối với nghĩa vụ tài chính phát sinh trước ngày đăng ký thay đổi.'
    ),
    bodyPara(
      '5. Ngoại trừ trường hợp tại khoản 2, người góp vốn trở thành thành viên kể từ thời điểm hoàn tất thanh toán và được ghi vào sổ đăng ký thành viên. Khi góp đủ vốn, Công ty cấp Giấy chứng nhận phần vốn góp tương ứng giá trị đã góp.'
    ),

    articleHeading('Điều 8. Quyền của thành viên'),
    bodyPara('1. Thành viên Hội đồng thành viên có các quyền cơ bản sau:'),
    subItemPara('a) Tham dự, phát biểu, đề xuất và biểu quyết các nội dung thuộc thẩm quyền Hội đồng thành viên;'),
    subItemPara('b) Sở hữu số phiếu biểu quyết tương ứng tỷ lệ phần vốn góp theo quy định Luật Doanh nghiệp;'),
    subItemPara('c) Nhận phần lợi nhuận phân chia tương ứng tỷ lệ vốn góp sau khi Công ty hoàn tất nghĩa vụ thuế và tài chính;'),
    subItemPara('d) Nhận phần giá trị tài sản còn lại tương ứng tỷ lệ vốn góp khi Công ty giải thể hoặc phá sản;'),
    subItemPara('đ) Được ưu tiên góp thêm vốn khi Công ty quyết định tăng vốn điều lệ;'),
    subItemPara('e) Định đoạt phần vốn góp thông qua chuyển nhượng, tặng cho hoặc hình thức khác theo pháp luật và Điều lệ;'),
    subItemPara('g) Tự mình hoặc nhân danh Công ty khởi kiện trách nhiệm dân sự đối với Chủ tịch Hội đồng thành viên, Giám đốc, người đại diện theo pháp luật và người quản lý khác theo Luật Doanh nghiệp;'),
    subItemPara('h) Các quyền khác theo Luật Doanh nghiệp và Điều lệ Công ty.'),
    bodyPara('2. Thành viên hoặc nhóm thành viên sở hữu từ 10% vốn điều lệ trở lên còn có thêm các quyền sau:'),
    subItemPara('a) Yêu cầu triệu tập họp Hội đồng thành viên giải quyết vấn đề thuộc thẩm quyền;'),
    subItemPara('b) Tra cứu, kiểm tra sổ ghi chép, giao dịch, sổ kế toán và báo cáo tài chính hằng năm;'),
    subItemPara('c) Xem xét, trích lục, sao chụp sổ đăng ký thành viên, biên bản, nghị quyết, quyết định của Hội đồng thành viên và tài liệu liên quan;'),
    subItemPara('d) Yêu cầu Tòa án hủy bỏ nghị quyết, quyết định của Hội đồng thành viên trong thời hạn 90 ngày kể từ ngày kết thúc họp nếu trình tự, thủ tục hoặc nội dung vi phạm pháp luật hoặc Điều lệ.'),
    bodyPara('3. Khi Công ty có một thành viên nắm giữ trên 90% vốn điều lệ thì nhóm thành viên còn lại đương nhiên được hưởng các quyền tại khoản 2 Điều này.'),

    articleHeading('Điều 9. Nghĩa vụ của thành viên Hội đồng thành viên'),
    bodyPara('1. Góp đủ, đúng hạn số vốn cam kết và chịu trách nhiệm tài sản trong phạm vi vốn góp theo Luật Doanh nghiệp.'),
    bodyPara('2. Không rút vốn đã góp ra khỏi Công ty dưới mọi hình thức, trừ các trường hợp được Luật Doanh nghiệp cho phép.'),
    bodyPara('3. Chấp hành nghiêm chỉnh Điều lệ Công ty.'),
    bodyPara('4. Tuân thủ và thực hiện các nghị quyết, quyết định hợp pháp của Hội đồng thành viên.'),
    bodyPara('5. Chịu trách nhiệm cá nhân nếu nhân danh Công ty thực hiện hành vi vi phạm pháp luật, giao dịch không vì lợi ích Công ty gây thiệt hại cho người khác, hoặc thanh toán nợ chưa đến hạn khi Công ty gặp rủi ro tài chính.'),
    bodyPara('6. Thực hiện các nghĩa vụ khác theo quy định pháp luật về doanh nghiệp.'),

    articleHeading('Điều 10. Mua lại phần vốn góp'),
    bodyPara('1. Thành viên có quyền đề nghị Công ty mua lại phần vốn góp nếu đã biểu quyết không tán thành nghị quyết, quyết định của Hội đồng thành viên về việc sửa đổi, bổ sung Điều lệ liên quan quyền, nghĩa vụ thành viên hoặc tổ chức lại Công ty.'),
    bodyPara('2. Đề nghị mua lại phải lập thành văn bản và gửi tới Công ty trong thời hạn 15 ngày kể từ ngày thông qua nghị quyết, quyết định nêu tại khoản 1.'),
    bodyPara('3. Trong 15 ngày kể từ ngày nhận văn bản yêu cầu, Công ty phải mua lại theo giá thị trường hoặc giá thỏa thuận nếu sau khi thanh toán vẫn bảo đảm trả đủ các khoản nợ và nghĩa vụ tài sản khác.'),
    bodyPara('4. Nếu Công ty không thanh toán được phần vốn yêu cầu mua lại thì thành viên được quyền tự do chuyển nhượng phần vốn đó cho thành viên khác hoặc cá nhân, tổ chức ngoài Công ty.'),

    articleHeading('Điều 11. Chuyển nhượng phần vốn góp'),
    bodyPara('1. Ngoài các trường hợp đặc biệt theo Luật Doanh nghiệp, thành viên muốn chuyển nhượng một phần hoặc toàn bộ vốn góp phải thực hiện theo trình tự:'),
    subItemPara('a) Chào bán phần vốn đó cho toàn bộ thành viên còn lại theo tỷ lệ tương ứng với cùng điều kiện chào bán;'),
    subItemPara('b) Chỉ được chuyển nhượng cho người không phải thành viên với cùng điều kiện chào bán nếu các thành viên còn lại không mua hoặc không mua hết trong vòng 30 ngày kể từ ngày chào bán.'),
    bodyPara('2. Bên chuyển nhượng vẫn giữ quyền và nghĩa vụ tương ứng cho đến khi thông tin bên nhận chuyển nhượng được cập nhật đầy đủ vào sổ đăng ký thành viên.'),
    bodyPara('3. Nếu việc chuyển nhượng làm Công ty chỉ còn 01 thành viên, Công ty phải tổ chức lại theo mô hình TNHH một thành viên và đăng ký thay đổi trong thời hạn 15 ngày kể từ ngày hoàn tất chuyển nhượng.'),
  ].join('');
}

function buildChapter3(): string {
  return [
    chapterHeading('Chương III', 'CƠ CẤU TỔ CHỨC QUẢN LÝ, NGUYÊN TẮC HOẠT ĐỘNG CỦA CÔNG TY'),

    articleHeading('Điều 12. Cơ cấu tổ chức quản lý – Người đại diện theo pháp luật'),
    bodyPara('1. Cơ cấu tổ chức quản lý của Công ty gồm có:'),
    wPara([{ text: 'Hội đồng thành viên:', size: 26 }], { align: 'left', leftIndent: 567, spaceBefore: 40, spaceAfter: 30 }),
    wPara([{ text: '{#thanh_vien}', size: 26 }], { align: 'left', spaceBefore: 0, spaceAfter: 0 }),
    wPara([{ text: '{{ho_ten_hoa}}', size: 26 }], { align: 'left', leftIndent: 1134, spaceBefore: 20, spaceAfter: 20 }),
    wPara([{ text: '{/thanh_vien}', size: 26 }], { align: 'left', spaceBefore: 0, spaceAfter: 0 }),
    wPara([{ text: '- Chủ tịch Hội đồng thành viên: {{chu_tich_hoi_dong_hoa}}', size: 26 }], {
      align: 'left',
      leftIndent: 567,
      spaceBefore: 60,
      spaceAfter: 30,
    }),
    wPara([{ text: '- {{ndd_chuc_danh}}: {{ndd_ho_ten_hoa}}', size: 26 }], {
      align: 'left',
      leftIndent: 567,
      spaceBefore: 30,
      spaceAfter: 60,
    }),
    bodyPara(
      '2. Người đại diện theo pháp luật là cá nhân đại diện cho Công ty thực hiện các quyền, nghĩa vụ phát sinh từ giao dịch, đại diện với tư cách nguyên đơn, bị đơn hoặc người có quyền lợi, nghĩa vụ liên quan trước Tòa án, Trọng tài và các quyền nghĩa vụ khác theo luật định.'
    ),
    bodyPara(
      'Công ty có {{so_luong_ndd_chu}} người đại diện theo pháp luật. Chức danh người đại diện theo pháp luật của Công ty là: {{danh_sach_chuc_danh_ndd}}.'
    ),
    bodyPara('3. Trách nhiệm hành xử của người đại diện theo pháp luật:'),
    subItemPara('+ Thực hiện quyền và nghĩa vụ được giao một cách trung thực, cẩn trọng, vì lợi ích hợp pháp của Công ty;'),
    subItemPara('+ Trung thành với Công ty, không lạm dụng vị trí, thông tin, bí quyết hay tài sản Công ty để tư lợi;'),
    subItemPara('+ Thông báo đầy đủ, kịp thời về doanh nghiệp mà bản thân hoặc người liên quan làm chủ hoặc nắm quyền chi phối;'),
    subItemPara('+ Chịu trách nhiệm cá nhân đối với thiệt hại gây ra do vi phạm nghĩa vụ.'),
    bodyPara(
      '4. Công ty luôn bảo đảm ít nhất một người đại diện theo pháp luật cư trú tại Việt Nam. Khi xuất cảnh khỏi Việt Nam, người đại diện duy nhất phải ủy quyền bằng văn bản cho cá nhân khác tại Việt Nam thực hiện quyền, nghĩa vụ và vẫn chịu trách nhiệm đối với việc thực hiện quyền, nghĩa vụ đã ủy quyền cho đến khi trở lại hoặc Hội đồng thành viên cử người thay thế.'
    ),
    bodyPara('5. Trong các trường hợp đặc biệt theo luật định, Tòa án có thẩm quyền có thể chỉ định người đại diện theo pháp luật tham gia tố tụng.'),

    articleHeading('Điều 13. Hội đồng thành viên'),
    bodyPara('1. Hội đồng thành viên là cơ quan quyết định cao nhất của Công ty, gồm toàn bộ thành viên cá nhân và người đại diện theo ủy quyền của thành viên tổ chức; họp định kỳ ít nhất mỗi năm một lần (hoặc theo quý khi cần thiết).'),
    bodyPara('2. Hội đồng thành viên có các quyền và nghĩa vụ chủ yếu sau:'),
    subItemPara('a) Quyết định chiến lược phát triển và kế hoạch kinh doanh hằng năm;'),
    subItemPara('b) Quyết định tăng, giảm vốn điều lệ, phương thức huy động vốn và phát hành trái phiếu;'),
    subItemPara('c) Quyết định dự án đầu tư phát triển, giải pháp mở rộng thị trường, tiếp thị và chuyển giao công nghệ;'),
    subItemPara('d) Thông qua hợp đồng vay, cho vay, bán tài sản hoặc giao dịch có giá trị từ 50% tổng giá trị tài sản trở lên theo báo cáo tài chính gần nhất;'),
    subItemPara('đ) Bầu, miễn nhiệm, bãi nhiệm Chủ tịch Hội đồng thành viên; bổ nhiệm, miễn nhiệm, ký và chấm dứt hợp đồng với Giám đốc, Kế toán trưởng;'),
    subItemPara('e) Quyết định mức lương, thù lao, thưởng và quyền lợi cho Chủ tịch Hội đồng thành viên, Giám đốc và Kế toán trưởng;'),
    subItemPara('g) Thông qua báo cáo tài chính năm, phương án phân phối lợi nhuận hoặc xử lý lỗ;'),
    subItemPara('h) Quyết định cơ cấu tổ chức quản lý; thành lập công ty con, chi nhánh, văn phòng đại diện;'),
    subItemPara('i) Sửa đổi, bổ sung Điều lệ; tổ chức lại, giải thể hoặc yêu cầu phá sản Công ty;'),
    subItemPara('k) Các quyền và nghĩa vụ khác theo Luật Doanh nghiệp và Điều lệ.'),

    articleHeading('Điều 14. Chủ tịch Hội đồng thành viên'),
    bodyPara('1. Hội đồng thành viên bầu một thành viên giữ chức Chủ tịch Hội đồng thành viên; Chủ tịch có thể kiêm nhiệm chức danh Giám đốc Công ty.'),
    bodyPara('2. Chủ tịch Hội đồng thành viên thực hiện chuẩn bị chương trình, kế hoạch và tài liệu họp; triệu tập, chủ trì cuộc họp hoặc tổ chức lấy ý kiến bằng văn bản; giám sát việc thi hành nghị quyết, quyết định; thay mặt Hội đồng thành viên ký ban hành nghị quyết, quyết định và thực hiện các quyền khác theo luật định.'),
    bodyPara('3. Nhiệm kỳ Chủ tịch Hội đồng thành viên không quá 05 năm và có thể được bầu lại không giới hạn số nhiệm kỳ.'),
    bodyPara('4. Khi vắng mặt hoặc không thể thực thi nhiệm vụ, Chủ tịch phải ủy quyền bằng văn bản cho một thành viên khác. Trường hợp không có người ủy quyền hoặc Chủ tịch mất năng lực, bị hạn chế theo pháp luật thì các thành viên còn lại triệu tập họp và bầu tạm Chủ tịch theo nguyên tắc đa số cho đến khi có quyết định mới.'),

    articleHeading('Điều 15. Giám đốc'),
    bodyPara('1. Giám đốc là người trực tiếp điều hành hoạt động kinh doanh hằng ngày và chịu trách nhiệm trước Hội đồng thành viên.'),
    bodyPara('2. Giám đốc tổ chức triển khai nghị quyết, quyết định, kế hoạch kinh doanh và phương án đầu tư; quyết định công việc thường nhật; ban hành quy chế quản lý nội bộ; bổ nhiệm, miễn nhiệm chức danh quản lý ngoài thẩm quyền Hội đồng thành viên; ký kết hợp đồng nhân danh Công ty; đề xuất cơ cấu tổ chức, phương án phân phối lợi nhuận hoặc xử lý lỗ; trình báo cáo tài chính hằng năm; tuyển dụng lao động và thực hiện quyền, nghĩa vụ khác theo Điều lệ và hợp đồng lao động.'),

    articleHeading('Điều 16. Điều kiện và thể thức tiến hành họp Hội đồng thành viên'),
    bodyPara('1. Cuộc họp Hội đồng thành viên lần thứ nhất hợp lệ khi số thành viên dự họp đại diện từ 65% vốn điều lệ trở lên.'),
    bodyPara('2. Nếu cuộc họp lần thứ nhất không đủ tỷ lệ:'),
    subItemPara('a) Triệu tập lần thứ hai trong vòng 15 ngày kể từ ngày dự định họp lần thứ nhất; cuộc họp hợp lệ khi số thành viên dự họp đại diện từ 50% vốn điều lệ trở lên;'),
    subItemPara('b) Nếu lần thứ hai vẫn không đủ điều kiện, triệu tập lần thứ ba trong vòng 10 ngày kể từ ngày dự định họp lần thứ hai; cuộc họp lần thứ ba được tiến hành không phụ thuộc số thành viên và tỷ lệ vốn điều lệ đại diện.'),
    bodyPara('3. Thành viên hoặc người đại diện theo ủy quyền tham dự và biểu quyết theo đúng thể thức do Điều lệ và Luật Doanh nghiệp quy định.'),
    bodyPara('4. Nếu chưa hoàn thành chương trình trong thời gian dự kiến, cuộc họp có thể kéo dài nhưng không quá 30 ngày kể từ ngày khai mạc.'),

    articleHeading('Điều 17. Nghị quyết, quyết định của Hội đồng thành viên'),
    bodyPara('1. Hội đồng thành viên thông qua nghị quyết, quyết định bằng biểu quyết tại cuộc họp hoặc lấy ý kiến bằng văn bản.'),
    bodyPara('2. Các nội dung sửa đổi, bổ sung Điều lệ; định hướng phát triển; bầu, miễn nhiệm Chủ tịch Hội đồng thành viên và bổ nhiệm, miễn nhiệm Giám đốc; thông qua báo cáo tài chính năm; tổ chức lại, giải thể Công ty phải được thông qua bằng biểu quyết tại cuộc họp.'),
    bodyPara('3. Tỷ lệ biểu quyết thông qua tại cuộc họp:'),
    subItemPara('a) Thông qua khi được số thành viên dự họp sở hữu từ 65% tổng số vốn góp của tất cả thành viên dự họp trở lên tán thành (trừ điểm b);'),
    subItemPara('b) Thông qua khi được số thành viên dự họp sở hữu từ 75% tổng số vốn góp của tất cả thành viên dự họp trở lên tán thành đối với quyết định bán tài sản có giá trị từ 50% tổng tài sản theo báo cáo tài chính gần nhất, sửa đổi Điều lệ, tổ chức lại hoặc giải thể Công ty.'),
    bodyPara('4. Thành viên được tính là dự họp và biểu quyết khi tham dự trực tiếp, ủy quyền cho người khác, họp trực tuyến/bỏ phiếu điện tử hoặc gửi phiếu biểu quyết qua thư, fax, thư điện tử.'),
    bodyPara('5. Nghị quyết, quyết định lấy ý kiến bằng văn bản được thông qua khi được số thành viên sở hữu từ 65% vốn điều lệ trở lên tán thành.'),

    articleHeading('Điều 18. Thủ tục thông qua nghị quyết, quyết định bằng hình thức lấy ý kiến bằng văn bản'),
    bodyPara('1. Chủ tịch Hội đồng thành viên quyết định việc lấy ý kiến bằng văn bản và tổ chức soạn thảo, gửi tờ trình, dự thảo nghị quyết cùng phiếu lấy ý kiến tới các thành viên.'),
    bodyPara('2. Phiếu lấy ý kiến ghi rõ tên, mã số doanh nghiệp, trụ sở chính; thông tin thành viên và tỷ lệ vốn góp; nội dung lấy ý kiến cùng các lựa chọn tán thành, không tán thành, không có ý kiến; thời hạn gửi trả phiếu và chữ ký Chủ tịch Hội đồng thành viên.'),
    bodyPara('3. Phiếu gửi về đúng hạn có đầy đủ nội dung và chữ ký là phiếu hợp lệ. Chủ tịch Hội đồng thành viên tổ chức kiểm phiếu, lập biên bản/báo cáo kết quả kiểm phiếu và gửi thông báo nghị quyết tới các thành viên trong 07 ngày làm việc kể từ ngày kết thúc thời hạn nhận phiếu. Người kiểm phiếu và Chủ tịch Hội đồng thành viên liên đới chịu trách nhiệm về tính chính xác, trung thực của kết quả kiểm phiếu.'),

    articleHeading('Điều 19. Hiệu lực nghị quyết, quyết định của Hội đồng thành viên'),
    bodyPara('1. Nghị quyết, quyết định có hiệu lực từ ngày được thông qua hoặc thời điểm ghi cụ thể trong văn bản.'),
    bodyPara('2. Nghị quyết, quyết định đạt 100% tổng vốn điều lệ tán thành có giá trị hợp pháp kể cả khi trình tự, thủ tục thông qua có thiếu sót.'),
    bodyPara('3. Trường hợp có yêu cầu Tòa án hoặc Trọng tài hủy bỏ, nghị quyết vẫn tiếp tục có hiệu lực thi hành cho đến khi quyết định hủy bỏ có hiệu lực pháp luật (trừ khi có quyết định áp dụng biện pháp khẩn cấp tạm thời).'),

    articleHeading('Điều 20. Thù lao, tiền lương, thưởng và nguyên tắc giải quyết tranh chấp'),
    bodyPara('1. Công ty chi trả thù lao, tiền lương, thưởng cho Chủ tịch Hội đồng thành viên, Giám đốc và người quản lý căn cứ hiệu quả kinh doanh; khoản chi này được hạch toán vào chi phí hợp lệ theo pháp luật thuế thu nhập doanh nghiệp và trình bày riêng trong báo cáo tài chính hằng năm.'),
    bodyPara('2. Mọi tranh chấp giữa các thành viên trước hết được ưu tiên giải quyết thông qua thương lượng, hòa giải; nếu không đạt thỏa thuận sẽ đưa ra Tòa án có thẩm quyền giải quyết theo pháp luật.'),
  ].join('');
}

function buildChapters4To6AndSignatures(): string {
  return [
    chapterHeading('Chương IV', 'NĂM TÀI CHÍNH, PHÂN PHỐI LỢI NHUẬN'),

    articleHeading('Điều 21. Năm tài chính'),
    bodyPara('Năm tài chính của Công ty bắt đầu từ ngày 01 tháng 01 và kết thúc vào ngày 31 tháng 12 dương lịch hằng năm. Năm tài chính đầu tiên tính từ ngày được cấp Giấy chứng nhận đăng ký doanh nghiệp đến hết ngày 31 tháng 12 của năm đó.'),

    articleHeading('Điều 22. Điều kiện chia lợi nhuận, phân phối lợi nhuận, lập quỹ và xử lý lỗ'),
    bodyPara('1. Công ty chỉ phân chia lợi nhuận cho thành viên khi kinh doanh có lãi, đã hoàn thành nghĩa vụ thuế và tài chính, đồng thời bảo đảm thanh toán đủ các khoản nợ và nghĩa vụ tài sản đến hạn sau khi chia.'),
    bodyPara('2. Sau khi hoàn thành nghĩa vụ nộp thuế và các nghĩa vụ tài sản đến hạn, Công ty trích lập các quỹ theo quy định pháp luật và phân phối lợi nhuận còn lại cho thành viên theo tỷ lệ vốn góp.'),
    bodyPara('3. Khi quyết toán năm tài chính bị lỗ, Hội đồng thành viên quyết định trích quỹ dự trữ để bù đắp hoặc chuyển lỗ sang các năm tài chính tiếp theo theo quy định pháp luật thuế.'),

    articleHeading('Điều 23. Thu hồi phần vốn góp đã hoàn trả hoặc lợi nhuận đã chia'),
    bodyPara('Nếu hoàn trả phần vốn góp hoặc chia lợi nhuận trái quy định Luật Doanh nghiệp, thành viên phải hoàn trả lại toàn bộ tiền, tài sản đã nhận cho Công ty và liên đới chịu trách nhiệm đối với các khoản nợ, nghĩa vụ tài sản tương ứng cho đến khi hoàn trả đủ.'),

    chapterHeading('Chương V', 'THÀNH LẬP, TỔ CHỨC LẠI, GIẢI THỂ'),

    articleHeading('Điều 24. Thành lập'),
    bodyPara('1. Công ty chính thức thành lập kể từ ngày được Cơ quan đăng ký kinh doanh cấp Giấy chứng nhận đăng ký doanh nghiệp.'),
    bodyPara('2. Các chi phí hợp lý liên quan đến việc thành lập được hạch toán vào chi phí của Công ty trong năm tài chính đầu tiên.'),

    articleHeading('Điều 25. Các trường hợp và điều kiện giải thể doanh nghiệp'),
    bodyPara('1. Công ty giải thể theo quyết định của Hội đồng thành viên; khi không đủ số lượng thành viên tối thiểu trong 06 tháng liên tục mà không chuyển đổi loại hình; hoặc khi bị thu hồi Giấy chứng nhận đăng ký doanh nghiệp.'),
    bodyPara('2. Công ty chỉ được giải thể khi bảo đảm thanh toán toàn bộ nợ, nghĩa vụ tài sản khác và không đang trong quá trình giải quyết tranh chấp tại Tòa án hoặc Trọng tài.'),

    articleHeading('Điều 26. Trình tự, thủ tục giải thể doanh nghiệp và thanh lý tài sản'),
    bodyPara('1. Hội đồng thành viên thông qua nghị quyết, quyết định giải thể nêu rõ tên, trụ sở, lý do giải thể, thời hạn và thủ tục thanh lý hợp đồng, thanh toán nợ, phương án xử lý nghĩa vụ lao động và có chữ ký Chủ tịch Hội đồng thành viên; đồng thời trực tiếp tổ chức thanh lý tài sản.'),
    bodyPara('2. Trong 07 ngày làm việc kể từ ngày thông qua, nghị quyết giải thể và biên bản họp được gửi tới Cơ quan đăng ký kinh doanh, Cơ quan thuế, người lao động, niêm yết công khai tại trụ sở, chi nhánh, văn phòng đại diện và đăng tải trên Cổng thông tin quốc gia về đăng ký doanh nghiệp (kèm phương án giải quyết nợ gửi chủ nợ nếu còn nghĩa vụ tài chính).'),
    bodyPara('3. Thứ tự ưu tiên thanh toán nợ: (a) nợ lương, trợ cấp thôi việc, bảo hiểm xã hội, y tế, thất nghiệp và quyền lợi người lao động; (b) nợ thuế; (c) các khoản nợ khác. Phần tài sản còn lại sau thanh toán chi phí giải thể và các khoản nợ được chia cho các thành viên theo tỷ lệ vốn góp.'),
    bodyPara('4. Người đại diện theo pháp luật nộp hồ sơ giải thể tới Cơ quan đăng ký kinh doanh trong 05 ngày làm việc kể từ ngày thanh toán hết toàn bộ khoản nợ.'),

    chapterHeading('Chương VI', 'ĐIỀU KHOẢN THI HÀNH'),

    articleHeading('Điều 27. Hiệu lực của Điều lệ'),
    bodyPara('Điều lệ này có hiệu lực kể từ ngày Công ty được Cơ quan đăng ký kinh doanh cấp Giấy chứng nhận đăng ký doanh nghiệp.'),

    articleHeading('Điều 28. Thể thức sửa đổi, bổ sung các điều khoản của Điều lệ'),
    bodyPara('1. Những nội dung chưa quy định trong bản Điều lệ này được áp dụng theo Luật Doanh nghiệp và các văn bản pháp luật liên quan.'),
    bodyPara('2. Nếu điều khoản nào trong Điều lệ trái quy định pháp luật hiện hành thì điều khoản đó không được áp dụng và sẽ được Hội đồng thành viên xem xét sửa đổi tại kỳ họp gần nhất.'),
    bodyPara('3. Mọi sửa đổi, bổ sung Điều lệ phải được Hội đồng thành viên họp thông qua theo đúng thể thức và tỷ lệ biểu quyết quy định tại Điều lệ này và Luật Doanh nghiệp.'),

    articleHeading('Điều 29. Điều khoản cuối cùng'),
    bodyPara('Bản Điều lệ này đã được toàn thể thành viên xem xét kỹ lưỡng từng chương, từng điều và cùng ký tên chấp thuận.'),
    bodyPara('Bản Điều lệ này gồm 6 chương 29 điều, được lập thành {{so_ban_dieu_le}} bản có giá trị pháp lý như nhau: 01 bản đăng ký tại Cơ quan đăng ký kinh doanh, 01 bản lưu tại trụ sở chính của Công ty và 01 bản cho mỗi thành viên.'),
    bodyPara('Mọi bản sao chụp chỉ có giá trị khi được Chủ tịch Hội đồng thành viên hoặc Giám đốc Công ty ký xác nhận.'),

    // Khối ngày ký & chữ ký tất cả thành viên
    wPara([{ text: '{{noi_ky}}, {{ngay_ky|date}}', italic: true, size: 26 }], {
      align: 'center',
      spaceBefore: 240,
      spaceAfter: 40,
    }),
    wPara([{ text: '(Chữ ký của tất cả các thành viên của công ty)', size: 26 }], {
      align: 'center',
      spaceBefore: 0,
      spaceAfter: 180,
    }),
    wPara([{ text: '{#thanh_vien}', size: 26 }], { align: 'left', spaceBefore: 0, spaceAfter: 0 }),
    wPara([{ text: '{{ho_ten_hoa}}', size: 26 }], {
      align: 'left',
      leftIndent: 567,
      spaceBefore: 920,
      spaceAfter: 120,
    }),
    wPara([{ text: '{/thanh_vien}', size: 26 }], { align: 'left', spaceBefore: 0, spaceAfter: 0 }),
  ].join('');
}

/**
 * Sinh file Word mẫu (.docx) hoàn chỉnh cho Điều lệ Công ty TNHH 2 thành viên trở lên
 */
export function buildDieuLeTnhh2tvDocxBuffer(): ArrayBuffer {
  const bodyXml = [
    buildPreambleAndChapter1(),
    buildChapter2(),
    buildChapter3(),
    buildChapters4To6AndSignatures(),
  ].join('');

  return buildPortraitDocxWithPageNumbers(bodyXml);
}

export const DIEU_LE_TNHH_2TV_TEMPLATE_ID = 'tpl_stc_dieu_le_tnhh_2tv';

/**
 * Tạo đối tượng BieuMauWord chuẩn sẵn sàng lưu lên Cloud Firestore (Kho mẫu Sở Tài chính)
 */
export function createDieuLeTnhh2tvTemplate(): BieuMauWord {
  const buffer = buildDieuLeTnhh2tvDocxBuffer();
  const inspected = inspectDocxTemplate(buffer);

  return {
    id: DIEU_LE_TNHH_2TV_TEMPLATE_ID,
    ten_bieu_mau: 'Điều lệ Công ty trách nhiệm hữu hạn hai thành viên trở lên',
    the_loai: 'SO_TAI_CHINH',
    nhom: 'DIEU_LE',
    hau_to_file: 'DieuLeCongTyTNHH2TV',
    ap_dung_loai_hinh: ['TNHH_2TV'],
    ap_dung_nghiep_vu: ['THANH_LAP_MOI', 'THAY_DOI_NOI_DUNG'],
    can_cu_phap_ly: 'Luật Doanh nghiệp 2020 & Luật số 76/2025/QH15 (6 Chương, 29 Điều)',
    phien_ban: 'v1.0',
    ngay_ap_dung: new Date().toISOString().slice(0, 10),
    trang_thai: 'HIEU_LUC',
    la_mau_mac_dinh: false,
    nguon_luu: 'CLOUD',
    ten_file_goc: 'Dieu_le_Cong_ty_TNHH_2TV_tro_len.docx',
    kich_thuoc_bytes: buffer.byteLength,
    ngay_tai_len: new Date().toISOString(),
    truong_phat_hien: inspected.truong_phat_hien,
    vong_lap_phat_hien: inspected.vong_lap_phat_hien,
    file_data: buffer,
  };
}

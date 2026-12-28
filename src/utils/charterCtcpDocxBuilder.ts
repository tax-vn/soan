/**
 * Trình tạo file Word mẫu (.docx) chuẩn OOXML khổ A4 dọc (Portrait)
 * cho ĐIỀU LỆ CÔNG TY CỔ PHẦN
 * (Nhóm Hồ sơ Sở Tài chính — 6 Chương, 57 Điều, căn cứ Luật Doanh nghiệp 2020 & Luật số 76/2025/QH15).
 *
 * Gồm đầy đủ 4 bảng chuẩn gộp ô:
 *  - Bảng 1 (Trang đầu): Danh sách cổ đông sáng lập (7 cột, gộp cột 5-6 Giấy tờ pháp lý).
 *  - Bảng 2 (Điều 4): Danh mục ngành, nghề kinh doanh (4 cột, hỗ trợ dòng chi tiết riêng).
 *  - Bảng 3 (Điều 7): Bảng vốn góp & loại cổ phần (9 cột, header 4 tầng + dòng Tổng cộng).
 *  - Bảng 4 (Điều 8): Bảng số lượng cổ phần cổ đông sáng lập đăng ký mua (7 cột, header 3 tầng + dòng Tổng cộng).
 * Kèm khung thông tin Người đại diện theo pháp luật (Điều 6), Cơ cấu tổ chức quản lý (Điều 26)
 * và khu vực ký tên của tất cả cổ đông sáng lập (Điều 57).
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
  const before = opts?.spaceBefore ?? 50;
  const after = opts?.spaceAfter ?? 50;
  const line = opts?.line ?? 270;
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
    line: 270,
    ...opts,
  });
}

function subItemPara(text: string): string {
  return wPara([{ text, size: 26 }], {
    align: 'both',
    firstLine: 567,
    leftIndent: 280,
    spaceBefore: 25,
    spaceAfter: 45,
    line: 270,
  });
}

function chapterDivider(): string {
  return wPara([{ text: '----------------------------------------------------', size: 24 }], {
    align: 'center',
    spaceBefore: 160,
    spaceAfter: 40,
    keepNext: true,
  });
}

function chapterHeading(chapterNum: string, title: string, withDivider = true): string {
  return [
    withDivider ? chapterDivider() : '',
    wPara([{ text: chapterNum, bold: true, size: 26 }], {
      align: 'center',
      spaceBefore: withDivider ? 40 : 180,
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
    spaceBefore: 130,
    spaceAfter: 50,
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
        <w:top w:w="50" w:type="dxa"/>
        <w:left w:w="55" w:type="dxa"/>
        <w:bottom w:w="50" w:type="dxa"/>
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

/** Bảng 1 (Trang đầu): Danh sách cổ đông sáng lập 7 cột (tổng 9468 dxa) */
function buildFoundingShareholdersTable(): string {
  const cols = [580, 1420, 860, 1120, 1660, 1780, 2048]; // sum = 9468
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
    hCell('Tên cổ đông sáng lập', cols[1], { vMerge: 'restart' }),
    hCell('Quốc tịch', cols[2], { vMerge: 'restart' }),
    hCell('Ngày, tháng, năm sinh', cols[3], { vMerge: 'restart' }),
    hCell(
      'Loại giấy tờ, số, ngày cấp, cơ quan cấp Giấy tờ pháp lý của cá nhân',
      cols[4] + cols[5],
      { gridSpan: 2 }
    ),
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

  const dCell = (
    text: string,
    width: number,
    align: 'left' | 'center' = 'center',
    noWrap = false
  ) =>
    wCell({
      width,
      vAlign: 'center',
      noWrap,
      contentXml: wPara([{ text, size: 22 }], {
        align,
        spaceBefore: 35,
        spaceAfter: 35,
        line: 230,
      }),
    });

  const dataRow = `<w:tr><w:trPr><w:cantSplit/></w:trPr>${[
    dCell('{#co_dong}{{stt}}', cols[0], 'center', true),
    dCell('{{ho_ten_hoa}}', cols[1], 'left'),
    dCell('{{quoc_tich}}', cols[2], 'center'),
    dCell('{{ngay_sinh}}', cols[3], 'center'),
    dCell('{{so_dinh_danh}}', cols[4], 'center', true),
    dCell('{{ngay_noi_cap_nhieu_dong}}', cols[5], 'center'),
    dCell('{{dia_chi_lien_lac}}{/co_dong}', cols[6], 'left'),
  ].join('')}</w:tr>`;

  return buildBorderedTableXml(cols, [row1, row2, rowNum, dataRow]);
}

/** Bảng 2 (Điều 4): Ngành, nghề kinh doanh 4 cột (tổng 9468 dxa) */
function buildBusinessLinesTable(): string {
  const cols = [620, 5948, 960, 1940]; // sum = 9468

  const headerRow = `<w:tr><w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>${[
    wCell({
      width: cols[0],
      vAlign: 'top',
      contentXml: wPara([{ text: 'STT', size: 22 }], {
        align: 'center',
        spaceBefore: 35,
        spaceAfter: 35,
        line: 230,
      }),
    }),
    wCell({
      width: cols[1],
      vAlign: 'top',
      contentXml: wPara([{ text: 'Tên ngành', size: 22 }], {
        align: 'center',
        spaceBefore: 35,
        spaceAfter: 35,
        line: 230,
      }),
    }),
    wCell({
      width: cols[2],
      vAlign: 'top',
      contentXml: wPara([{ text: 'Mã ngành', size: 22 }], {
        align: 'center',
        spaceBefore: 35,
        spaceAfter: 35,
        line: 230,
      }),
    }),
    wCell({
      width: cols[3],
      vAlign: 'top',
      contentXml: wPara(
        [
          {
            text: 'Ngành, nghề kinh doanh chính (đánh dấu X để chọn một trong các ngành, nghề đã kê khai)',
            size: 22,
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
      contentXml: wPara([{ text: '{#nganh_nghe}{{stt}}.', size: 22 }], {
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
        wPara([{ text: '{{ten_nganh}}', size: 22 }], {
          align: 'left',
          spaceBefore: 30,
          spaceAfter: 15,
          line: 230,
        }),
        wPara([{ text: '{#co_chi_tiet}{{chi_tiet_dieu_le}}{/co_chi_tiet}', size: 22 }], {
          align: 'left',
          spaceBefore: 0,
          spaceAfter: 25,
          line: 230,
        }),
      ].join(''),
    }),
    wCell({
      width: cols[2],
      vAlign: 'center',
      contentXml: wPara([{ text: '{{ma_nganh}}', size: 22 }], {
        align: 'center',
        spaceBefore: 30,
        spaceAfter: 30,
        line: 230,
      }),
    }),
    wCell({
      width: cols[3],
      vAlign: 'center',
      contentXml: wPara([{ text: '{{dau_nganh_chinh}}{/nganh_nghe}', size: 22 }], {
        align: 'center',
        spaceBefore: 30,
        spaceAfter: 30,
        line: 230,
      }),
    }),
  ].join('')}</w:tr>`;

  return buildBorderedTableXml(cols, [headerRow, dataRow]);
}

/** Bảng 3 (Điều 7): Cơ cấu vốn góp và loại cổ phần 9 cột, header 4 tầng + Tổng cộng (tổng 9468 dxa) */
function buildShareCapitalTable(): string {
  const cols = [460, 2060, 1040, 860, 1040, 860, 940, 820, 1388]; // sum = 9468
  const hCell = (text: string, width: number, extra?: Partial<CellSpec>) =>
    wCell({
      width,
      vAlign: 'center',
      contentXml: wPara([{ text, bold: true, size: 21 }], {
        align: 'center',
        spaceBefore: 25,
        spaceAfter: 25,
        line: 220,
      }),
      ...extra,
    });

  const row1 = `<w:tr><w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>${[
    hCell('STT', cols[0], { vMerge: 'restart' }),
    hCell('Tên cổ đông góp vốn', cols[1], { vMerge: 'restart' }),
    hCell(
      'Vốn góp (Triệu đồng)',
      cols[2] + cols[3] + cols[4] + cols[5] + cols[6] + cols[7],
      { gridSpan: 6 }
    ),
    hCell('Thời điểm góp vốn', cols[8], { vMerge: 'restart' }),
  ].join('')}</w:tr>`;

  const row2 = `<w:tr><w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>${[
    wCell({ width: cols[0], vMerge: 'continue' }),
    wCell({ width: cols[1], vMerge: 'continue' }),
    hCell('Tổng số cổ phần', cols[2] + cols[3], { gridSpan: 2 }),
    hCell('Loại cổ phần', cols[4] + cols[5] + cols[6] + cols[7], { gridSpan: 4 }),
    wCell({ width: cols[8], vMerge: 'continue' }),
  ].join('')}</w:tr>`;

  const row3 = `<w:tr><w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>${[
    wCell({ width: cols[0], vMerge: 'continue' }),
    wCell({ width: cols[1], vMerge: 'continue' }),
    hCell('Số lượng', cols[2], { vMerge: 'restart' }),
    hCell('Giá trị', cols[3], { vMerge: 'restart' }),
    hCell('Phổ thông', cols[4] + cols[5], { gridSpan: 2 }),
    hCell('Ưu đãi........', cols[6] + cols[7], { gridSpan: 2 }),
    wCell({ width: cols[8], vMerge: 'continue' }),
  ].join('')}</w:tr>`;

  const row4 = `<w:tr><w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>${[
    wCell({ width: cols[0], vMerge: 'continue' }),
    wCell({ width: cols[1], vMerge: 'continue' }),
    wCell({ width: cols[2], vMerge: 'continue' }),
    wCell({ width: cols[3], vMerge: 'continue' }),
    hCell('Số lượng', cols[4]),
    hCell('Giá trị', cols[5]),
    hCell('Số lượng', cols[6]),
    hCell('Giá trị', cols[7]),
    wCell({ width: cols[8], vMerge: 'continue' }),
  ].join('')}</w:tr>`;

  const dCell = (text: string, width: number, align: 'left' | 'center' = 'center') =>
    wCell({
      width,
      vAlign: 'center',
      contentXml: wPara([{ text, size: 21 }], {
        align,
        spaceBefore: 30,
        spaceAfter: 30,
        line: 225,
      }),
    });

  const dataRow = `<w:tr><w:trPr><w:cantSplit/></w:trPr>${[
    dCell('{#co_dong}{{stt}}', cols[0], 'center'),
    dCell('{{ho_ten_hoa}}', cols[1], 'left'),
    dCell('{{so_co_phan|number}}', cols[2], 'center'),
    dCell('{{so_von_gop_trieu}}', cols[3], 'center'),
    dCell('{{so_co_phan_pho_thong|number}}', cols[4], 'center'),
    dCell('{{gia_tri_cp_pho_thong_trieu}}', cols[5], 'center'),
    dCell('{{so_co_phan_uu_dai|number}}', cols[6], 'center'),
    dCell('{{gia_tri_cp_uu_dai_trieu}}', cols[7], 'center'),
    dCell('{{thoi_han_gop_ngan}}{/co_dong}', cols[8], 'center'),
  ].join('')}</w:tr>`;

  const totalRow = `<w:tr><w:trPr><w:cantSplit/></w:trPr>${[
    wCell({
      width: cols[0] + cols[1],
      gridSpan: 2,
      vAlign: 'center',
      contentXml: wPara([{ text: 'Tổng cộng', size: 22 }], {
        align: 'center',
        spaceBefore: 30,
        spaceAfter: 30,
        line: 225,
      }),
    }),
    dCell('{{tong_so_co_phan_dang_ky|number}}', cols[2], 'center'),
    dCell('{{von_dieu_le_trieu}}', cols[3], 'center'),
    dCell('{{tong_cp_pho_thong|number}}', cols[4], 'center'),
    dCell('{{tong_gia_tri_cp_pho_thong_trieu}}', cols[5], 'center'),
    dCell('{{tong_cp_uu_dai|number}}', cols[6], 'center'),
    dCell('{{tong_gia_tri_cp_uu_dai_trieu}}', cols[7], 'center'),
    dCell('', cols[8], 'center'),
  ].join('')}</w:tr>`;

  return buildBorderedTableXml(cols, [row1, row2, row3, row4, dataRow, totalRow]);
}

/** Bảng 4 (Điều 8): Số lượng cổ phần cổ đông sáng lập đăng ký mua 7 cột, header 3 tầng + Tổng cộng (tổng 9468 dxa) */
function buildFoundingSubscriptionTable(): string {
  const cols = [500, 2400, 1140, 1140, 1660, 1260, 1368]; // sum = 9468
  const hCell = (text: string, width: number, extra?: Partial<CellSpec>) =>
    wCell({
      width,
      vAlign: 'center',
      contentXml: wPara([{ text, bold: true, size: 21 }], {
        align: 'center',
        spaceBefore: 25,
        spaceAfter: 25,
        line: 220,
      }),
      ...extra,
    });

  const row1 = `<w:tr><w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>${[
    hCell('STT', cols[0], { vMerge: 'restart' }),
    hCell('Tên cổ đông', cols[1], { vMerge: 'restart' }),
    hCell('Vốn góp (Triệu đồng)', cols[2] + cols[3] + cols[4], { gridSpan: 3 }),
    hCell('Số cổ phần', cols[5], { vMerge: 'restart' }),
    hCell('Thời điểm góp vốn', cols[6], { vMerge: 'restart' }),
  ].join('')}</w:tr>`;

  const row2 = `<w:tr><w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>${[
    wCell({ width: cols[0], vMerge: 'continue' }),
    wCell({ width: cols[1], vMerge: 'continue' }),
    hCell('Tổng số', cols[2], { vMerge: 'restart' }),
    hCell('Trong đó chia ra', cols[3] + cols[4], { gridSpan: 2 }),
    wCell({ width: cols[5], vMerge: 'continue' }),
    wCell({ width: cols[6], vMerge: 'continue' }),
  ].join('')}</w:tr>`;

  const row3 = `<w:tr><w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>${[
    wCell({ width: cols[0], vMerge: 'continue' }),
    wCell({ width: cols[1], vMerge: 'continue' }),
    wCell({ width: cols[2], vMerge: 'continue' }),
    hCell('Tiền VN', cols[3]),
    hCell('Tài sản khác (ghi rõ trị giá)', cols[4]),
    wCell({ width: cols[5], vMerge: 'continue' }),
    wCell({ width: cols[6], vMerge: 'continue' }),
  ].join('')}</w:tr>`;

  const dCell = (text: string, width: number, align: 'left' | 'center' = 'center') =>
    wCell({
      width,
      vAlign: 'center',
      contentXml: wPara([{ text, size: 21 }], {
        align,
        spaceBefore: 30,
        spaceAfter: 30,
        line: 225,
      }),
    });

  const dataRow = `<w:tr><w:trPr><w:cantSplit/></w:trPr>${[
    dCell('{#co_dong}{{stt}}', cols[0], 'center'),
    dCell('{{ho_ten_hoa}}', cols[1], 'left'),
    dCell('{{so_von_gop_trieu}}', cols[2], 'center'),
    dCell('{{von_tien_vn_trieu_hoac_0}}', cols[3], 'center'),
    dCell('{{von_tai_san_khac_hoac_0}}', cols[4], 'center'),
    dCell('{{so_co_phan|number}}', cols[5], 'center'),
    dCell('{{thoi_han_gop_ngan}}{/co_dong}', cols[6], 'center'),
  ].join('')}</w:tr>`;

  const totalRow = `<w:tr><w:trPr><w:cantSplit/></w:trPr>${[
    wCell({
      width: cols[0] + cols[1],
      gridSpan: 2,
      vAlign: 'center',
      contentXml: wPara([{ text: 'Tổng cộng', size: 22 }], {
        align: 'center',
        spaceBefore: 30,
        spaceAfter: 30,
        line: 225,
      }),
    }),
    dCell('{{von_dieu_le_trieu}}', cols[2], 'center'),
    dCell('{{tong_von_tien_vn_hoac_0}}', cols[3], 'center'),
    dCell('{{tong_von_tai_san_khac_hoac_0}}', cols[4], 'center'),
    dCell('{{tong_so_co_phan_dang_ky|number}}', cols[5], 'center'),
    dCell('', cols[6], 'center'),
  ].join('')}</w:tr>`;

  return buildBorderedTableXml(cols, [row1, row2, row3, dataRow, totalRow]);
}

/**
 * Tạo ArrayBuffer file .docx Điều lệ Công ty Cổ phần
 * (6 Chương, 57 Điều, 4 bảng chuẩn gộp ô)
 */
export function buildDieuLeCtcpDocxBuffer(): ArrayBuffer {
  const blocks: string[] = [];

  // ==================== PHẦN MỞ ĐẦU (TRANG 1) ====================
  blocks.push(
    wPara([{ text: 'CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM', size: 26 }], {
      align: 'center',
      spaceBefore: 0,
      spaceAfter: 20,
      line: 240,
    }),
    wPara([{ text: 'Độc lập – Tự do – Hạnh phúc', size: 26 }], {
      align: 'center',
      spaceBefore: 0,
      spaceAfter: 20,
      line: 240,
    }),
    wPara([{ text: '---------------------------', bold: true, size: 24 }], {
      align: 'center',
      spaceBefore: 0,
      spaceAfter: 80,
      line: 220,
    }),
    wPara([{ text: 'ĐIỀU LỆ', bold: true, size: 32 }], {
      align: 'center',
      spaceBefore: 40,
      spaceAfter: 80,
      line: 260,
    }),
    wPara([{ text: '{{ten_cong_ty_hoa}}', bold: true, size: 28 }], {
      align: 'center',
      spaceBefore: 20,
      spaceAfter: 160,
      line: 260,
    }),
    bodyPara(
      'Căn cứ Luật Doanh nghiệp 2020 (được sửa đổi, bổ sung theo Luật số 76/2025/QH15) và các văn bản quy phạm pháp luật hiện hành. Chúng tôi, gồm những cổ đông sáng lập có tên sau:'
    ),
    buildFoundingShareholdersTable(),
    bodyPara(
      'Cùng nhau thống nhất ban hành Điều lệ {{ten_cong_ty_hoa}} (dưới đây gọi tắt là Công ty) với các chương, điều và khoản sau đây:',
      { spaceBefore: 100, spaceAfter: 100 }
    )
  );

  // ==================== CHƯƠNG I: ĐIỀU KHOẢN CHUNG ====================
  blocks.push(
    chapterHeading('CHƯƠNG I', 'Điều Khoản Chung', false),

    articleHeading('Điều 1. Phạm vi trách nhiệm'),
    bodyPara(
      'Mỗi cổ đông sáng lập và các cổ đông khác của Công ty chỉ chịu trách nhiệm về các khoản nợ và nghĩa vụ tài sản khác của doanh nghiệp trong phạm vi số vốn đã góp vào Công ty.'
    ),

    articleHeading('Điều 2. Tên Doanh nghiệp'),
    wPara([{ text: '- Tên công ty viết bằng tiếng Việt: {{ten_cong_ty_hoa}}', size: 26 }], {
      align: 'left',
      spaceBefore: 30,
      spaceAfter: 35,
    }),
    wPara([{ text: '- Tên công ty viết bằng tiếng nước ngoài: {{ten_nuoc_ngoai}}', size: 26 }], {
      align: 'left',
      spaceBefore: 30,
      spaceAfter: 35,
    }),
    wPara([{ text: '- Tên công ty viết tắt: {{ten_viet_tat}}', size: 26 }], {
      align: 'left',
      spaceBefore: 30,
      spaceAfter: 45,
    }),

    articleHeading('Điều 3. Trụ sở Công ty'),
    wPara([{ text: '- Địa chỉ trụ sở chính: {{dia_chi_tru_so_day_du}}.', size: 26 }], {
      align: 'both',
      spaceBefore: 30,
      spaceAfter: 40,
    }),
    wPara(
      [
        { text: 'Điện thoại (', size: 26 },
        { text: 'nếu có', italic: true, size: 26 },
        { text: '): {{dien_thoai}}     Fax (', size: 26 },
        { text: 'nếu có', italic: true, size: 26 },
        { text: '): {{fax}}', size: 26 },
      ],
      { align: 'left', spaceBefore: 20, spaceAfter: 60 }
    ),

    articleHeading('Điều 4. Mục tiêu hoạt động và ngành, nghề kinh doanh'),
    bodyPara('1. Ngành, nghề kinh doanh mà Công ty đăng ký gồm:'),
    buildBusinessLinesTable(),
    bodyPara(
      'Trong quá trình hoạt động, Công ty được bổ sung hoặc điều chỉnh ngành, nghề kinh doanh theo nghị quyết của Đại hội đồng cổ đông và thực hiện thông báo đến cơ quan đăng ký kinh doanh để cập nhật trên Cổng thông tin quốc gia về đăng ký doanh nghiệp theo đúng quy định pháp luật.',
      { spaceBefore: 90 }
    ),
    bodyPara(
      '2. Đối với các ngành, nghề đầu tư kinh doanh có điều kiện, Công ty cam kết đáp ứng đầy đủ điều kiện trước khi tiến hành và duy trì xuyên suốt thời gian hoạt động.'
    ),

    articleHeading('Điều 5. Thời hạn hoạt động'),
    bodyPara(
      'Thời hạn hoạt động của Công ty là: {{thoi_han_hoat_dong}} năm kể từ ngày được cơ quan đăng ký kinh doanh cấp Giấy chứng nhận đăng ký doanh nghiệp.'
    ),
    bodyPara(
      'Công ty có thể chấm dứt hoạt động trước hạn hoặc gia hạn thời gian hoạt động theo quyết định của Đại hội đồng cổ đông hoặc theo quy định của pháp luật.'
    ),

    articleHeading('Điều 6. Người đại diện theo pháp luật'),
    bodyPara('1. Theo Điều lệ này, Công ty có {{so_luong_ndd_chu}} người đại diện theo pháp luật.'),
    wPara([{ text: '{#nguoi_dai_dien}', size: 22 }], { spaceBefore: 0, spaceAfter: 0 }),
    wPara(
      [
        { text: '- Họ và tên (', size: 26 },
        { text: 'ghi bằng chữ in hoa', italic: true, size: 26 },
        { text: '): {{ho_ten_hoa}}          Giới tính: {{gioi_tinh}}', size: 26 },
      ],
      { align: 'left', spaceBefore: 30, spaceAfter: 30 }
    ),
    wPara([{ text: 'Chức danh: {{chuc_danh}}', size: 26 }], {
      align: 'left',
      spaceBefore: 25,
      spaceAfter: 30,
    }),
    wPara(
      [
        {
          text: 'Sinh ngày: {{ngay_sinh}}     Dân tộc: {{dan_toc}}     Quốc tịch: {{quoc_tich}}',
          size: 26,
        },
      ],
      { align: 'left', spaceBefore: 25, spaceAfter: 30 }
    ),
    wPara([{ text: 'Số định danh cá nhân: {{so_dinh_danh}}', size: 26 }], {
      align: 'left',
      spaceBefore: 25,
      spaceAfter: 30,
    }),
    wPara([{ text: 'Ngày cấp: {{ngay_cap_giay_to}}', size: 26 }], {
      align: 'left',
      spaceBefore: 25,
      spaceAfter: 30,
    }),
    wPara([{ text: 'Nơi cấp: {{noi_cap_giay_to}}', size: 26 }], {
      align: 'left',
      spaceBefore: 25,
      spaceAfter: 30,
    }),
    wPara([{ text: 'Địa chỉ liên lạc: {{dia_chi_lien_lac}}', size: 26 }], {
      align: 'both',
      spaceBefore: 25,
      spaceAfter: 45,
    }),
    wPara([{ text: '{/nguoi_dai_dien}', size: 22 }], { spaceBefore: 0, spaceAfter: 20 }),
    bodyPara(
      '2. Trường hợp Công ty có một người đại diện theo pháp luật thì Chủ tịch Hội đồng quản trị hoặc Giám đốc (Tổng giám đốc) đảm nhiệm vai trò này. Nếu Công ty có từ hai người đại diện theo pháp luật trở lên thì Chủ tịch Hội đồng quản trị và Giám đốc (Tổng giám đốc) đương nhiên đều là người đại diện theo pháp luật của Công ty.'
    )
  );

  // ==================== CHƯƠNG II: VỐN ĐIỀU LỆ - CỔ ĐÔNG - CỔ PHẦN - CỔ PHIẾU ====================
  blocks.push(
    chapterHeading('CHƯƠNG II', 'Vốn điều lệ - Cổ Đông - Cổ phần - Cổ phiếu'),

    articleHeading('Điều 7. Vốn điều lệ'),
    bodyPara(
      'Vốn điều lệ của Công ty là: {{von_dieu_le|number}} đồng ({{von_dieu_le_chu}}) bằng tiền Việt Nam.'
    ),
    bodyPara(
      'Số vốn này được chia thành: {{tong_so_co_phan|number}} cổ phần ({{tong_so_co_phan_chu}}).'
    ),
    bodyPara(
      'Mệnh giá cổ phần: {{menh_gia_co_phan|number}} đồng ({{menh_gia_co_phan_chu}}).'
    ),
    bodyPara('Trong đó:'),
    bodyPara(
      'Tổng số cổ phần cổ đông đăng ký mua: {{tong_so_co_phan_dang_ky|number}} cổ phần ({{tong_so_co_phan_dang_ky_chu}}).'
    ),
    bodyPara(
      'Tổng số cổ phần dự kiến chào bán: {{co_phan_du_kien_ban|number}} cổ phần ({{co_phan_du_kien_ban_chu}}).'
    ),
    bodyPara('Cơ cấu góp vốn cụ thể của các cổ đông như sau:'),
    buildShareCapitalTable(),
    bodyPara(
      'Vốn điều lệ có thể được tăng thêm hoặc điều chỉnh giảm tùy theo nhu cầu hoạt động sản xuất kinh doanh của Công ty trên cơ sở nghị quyết hợp lệ của Đại hội đồng cổ đông.',
      { spaceBefore: 90 }
    ),

    articleHeading('Điều 8. Cổ phần'),
    bodyPara(
      '1. Công ty cổ phần bắt buộc phải phát hành cổ phần phổ thông; cá nhân, tổ chức nắm giữ loại cổ phần này được gọi là cổ đông phổ thông.'
    ),
    bodyPara(
      '2. Ngoài cổ phần phổ thông, Công ty có thể phát hành thêm các loại cổ phần ưu đãi cho cổ đông ưu đãi, gồm: cổ phần ưu đãi biểu quyết; cổ phần ưu đãi cổ tức; cổ phần ưu đãi hoàn lại và các loại cổ phần ưu đãi khác theo nghị quyết Đại hội đồng cổ đông.'
    ),
    bodyPara(
      '3. Đại hội đồng cổ đông quyết định đối tượng được mua cổ phần ưu đãi cổ tức, cổ phần ưu đãi hoàn lại và các loại cổ phần ưu đãi khác.'
    ),
    bodyPara(
      '4. Mọi cổ phần thuộc cùng một loại đều mang lại cho chủ sở hữu các quyền, nghĩa vụ và lợi ích tương đương nhau.'
    ),
    bodyPara(
      '5. Cổ phần phổ thông không được chuyển đổi sang cổ phần ưu đãi; ngược lại, cổ phần ưu đãi có thể chuyển đổi thành cổ phần phổ thông khi được Đại hội đồng cổ đông chấp thuận.'
    ),
    bodyPara('6. Số lượng cổ phần các cổ đông sáng lập đăng ký mua:'),
    buildFoundingSubscriptionTable(),

    articleHeading('Điều 9. Quyền của cổ đông phổ thông'),
    bodyPara('1. Cổ đông phổ thông được hưởng các quyền cơ bản sau:'),
    subItemPara(
      'a) Tham dự, phát biểu tại cuộc họp Đại hội đồng cổ đông và biểu quyết trực tiếp hoặc thông qua người đại diện ủy quyền, với nguyên tắc mỗi cổ phần phổ thông tương ứng một phiếu biểu quyết;'
    ),
    subItemPara('b) Được chia cổ tức theo mức do Đại hội đồng cổ đông phê duyệt;'),
    subItemPara(
      'c) Được quyền ưu tiên đăng ký mua cổ phần mới phát hành theo tỷ lệ nắm giữ cổ phần phổ thông hiện có;'
    ),
    subItemPara(
      'd) Tự do chuyển nhượng cổ phần của mình cho tổ chức, cá nhân khác, trừ các hạn chế đối với cổ đông sáng lập trong 03 năm đầu và trường hợp Điều lệ có quy định hạn chế;'
    ),
    subItemPara(
      'đ) Tra cứu, trích lục tên và địa chỉ liên lạc trong danh sách cổ đông có quyền biểu quyết và yêu cầu chỉnh sửa thông tin chưa chính xác về mình;'
    ),
    subItemPara(
      'e) Xem xét, trích lục hoặc sao chụp Điều lệ Công ty, biên bản họp và nghị quyết của Đại hội đồng cổ đông;'
    ),
    subItemPara(
      'g) Được chia phần giá trị tài sản còn lại tương ứng tỷ lệ sở hữu cổ phần khi Công ty giải thể hoặc phá sản.'
    ),
    bodyPara(
      '2. Cổ đông hoặc nhóm cổ đông nắm giữ từ 5% tổng số cổ phần phổ thông trở lên có quyền xem xét, trích lục biên bản và nghị quyết Hội đồng quản trị, báo cáo tài chính bán niên và hằng năm, báo cáo của Ban kiểm soát (nếu có), các hợp đồng thuộc thẩm quyền Hội đồng quản trị (ngoại trừ bí mật kinh doanh); yêu cầu triệu tập họp Đại hội đồng cổ đông bất thường khi Hội đồng quản trị vi phạm nghiêm trọng quyền cổ đông hoặc vượt thẩm quyền; và đề nghị Ban kiểm soát kiểm tra những vấn đề quản trị cụ thể bằng văn bản nêu rõ thông tin cổ đông, số cổ phần, nội dung và mục đích kiểm tra.'
    ),
    bodyPara(
      '3. Yêu cầu triệu tập họp Đại hội đồng cổ đông bất thường phải lập thành văn bản kèm thông tin định danh cổ đông/nhóm cổ đông, tỷ lệ sở hữu, lý do cụ thể và tài liệu chứng minh vi phạm của Hội đồng quản trị.'
    ),
    bodyPara(
      '4. Cổ đông hoặc nhóm cổ đông sở hữu từ 10% tổng số cổ phần phổ thông trở lên có quyền hợp nhóm để đề cử ứng viên vào Hội đồng quản trị và Ban kiểm soát; việc hợp nhóm phải thông báo cho các cổ đông dự họp trước giờ khai mạc. Trường hợp số ứng viên được đề cử ít hơn số lượng cần bầu thì số còn lại do Hội đồng quản trị, Ban kiểm soát và các cổ đông khác giới thiệu.'
    ),

    articleHeading('Điều 10. Nghĩa vụ của cổ đông phổ thông'),
    bodyPara(
      '1. Thanh toán đầy đủ số cổ phần đã đăng ký mua trong thời hạn 90 ngày kể từ ngày Công ty được cấp Giấy chứng nhận đăng ký doanh nghiệp; chịu trách nhiệm về nợ và nghĩa vụ tài sản của Công ty giới hạn trong phần vốn đã góp. Cổ đông không được rút vốn cổ phần phổ thông ra khỏi Công ty dưới bất kỳ hình thức nào, trừ trường hợp bán lại cho Công ty hoặc người khác; nếu vi phạm thì thành viên Hội đồng quản trị và người đại diện theo pháp luật cùng liên đới chịu trách nhiệm trong phạm vi giá trị cổ phần bị rút.'
    ),
    bodyPara('2. Chấp hành nghiêm chỉnh Điều lệ, quy chế nội bộ và các nghị quyết hợp pháp của Đại hội đồng cổ đông, Hội đồng quản trị.'),
    bodyPara(
      '3. Chịu trách nhiệm cá nhân nếu nhân danh Công ty thực hiện hành vi trái pháp luật, giao dịch tư lợi hoặc thanh toán nợ chưa đến hạn khi Công ty đứng trước rủi ro tài chính.'
    ),

    articleHeading('Điều 11. Cổ phần phổ thông của cổ đông sáng lập'),
    bodyPara(
      '1. Các cổ đông sáng lập phải cùng nhau đăng ký mua tối thiểu 20% tổng số cổ phần phổ thông được quyền chào bán tại thời điểm đăng ký thành lập và góp đủ trong vòng 90 ngày kể từ ngày cấp Giấy chứng nhận đăng ký doanh nghiệp.'
    ),
    bodyPara(
      '2. Công ty có nghĩa vụ thông báo tiến độ góp vốn cổ phần cho cơ quan đăng ký kinh doanh đúng thời hạn; người đại diện theo pháp luật chịu trách nhiệm cá nhân nếu thông báo chậm hoặc sai sự thật gây thiệt hại.'
    ),
    bodyPara(
      '3. Nếu có cổ đông sáng lập không thanh toán đủ số cổ phần cam kết, phần chưa góp được xử lý bằng cách để các cổ đông sáng lập còn lại góp theo tỷ lệ, hoặc một số cổ đông sáng lập nhận góp, hoặc huy động nhà đầu tư mới (người góp thay trở thành cổ đông sáng lập và người không góp chấm dứt tư cách cổ đông). Các cổ đông sáng lập liên đới chịu trách nhiệm trong phạm vi phần chưa góp đủ.'
    ),
    bodyPara(
      '4. Số cổ phần được quyền chào bán chưa được đăng ký mua hết phải hoàn tất chào bán trong thời hạn 03 năm kể từ ngày cấp Giấy chứng nhận đăng ký doanh nghiệp.'
    ),
    bodyPara(
      '5. Trong 03 năm đầu kể từ ngày thành lập, cổ đông sáng lập được tự do chuyển nhượng cổ phần phổ thông cho cổ đông sáng lập khác, nhưng chỉ được chuyển nhượng cho người ngoài khi Đại hội đồng cổ đông thông qua (cổ đông chuyển nhượng không biểu quyết vấn đề này và bên nhận trở thành cổ đông sáng lập). Sau 03 năm, mọi hạn chế chuyển nhượng này chấm dứt.'
    ),

    articleHeading('Điều 12. Cổ phần ưu đãi biểu quyết và quyền của cổ đông sở hữu'),
    bodyPara(
      '1. Cổ phần ưu đãi biểu quyết mang nhiều phiếu biểu quyết hơn cổ phần phổ thông với tỷ lệ quy đổi là 02 phiếu trên 01 cổ phần (2/1).'
    ),
    bodyPara(
      '2. Chỉ cổ đông sáng lập (hoặc tổ chức được Chính phủ ủy quyền) mới được sở hữu cổ phần ưu đãi biểu quyết; hiệu lực ưu đãi của cổ đông sáng lập kéo dài trong 03 năm kể từ ngày cấp Giấy chứng nhận đăng ký doanh nghiệp, sau đó tự động chuyển thành cổ phần phổ thông.'
    ),
    bodyPara(
      '3. Cổ đông sở hữu cổ phần ưu đãi biểu quyết có quyền biểu quyết theo số phiếu ưu đãi và hưởng các quyền khác như cổ đông phổ thông, nhưng không được chuyển nhượng cổ phần đó cho người khác (trừ trường hợp theo bản án, quyết định của Tòa án hoặc thừa kế).'
    ),

    articleHeading('Điều 13. Cổ phần ưu đãi cổ tức và quyền của cổ đông sở hữu'),
    bodyPara(
      '1. Cổ phần ưu đãi cổ tức được chi trả mức cổ tức cao hơn hoặc ổn định hằng năm so với cổ phần phổ thông, bao gồm cổ tức cố định (không phụ thuộc kết quả kinh doanh) và cổ tức thưởng ghi cụ thể trên cổ phiếu.'
    ),
    bodyPara(
      '2. Cổ đông ưu đãi cổ tức được nhận cổ tức ưu đãi, được chia tài sản còn lại sau khi thanh toán nợ và cổ phần ưu đãi hoàn lại khi Công ty giải thể/phá sản, và hưởng các quyền như cổ đông phổ thông ngoại trừ quyền biểu quyết, dự họp Đại hội đồng cổ đông và đề cử thành viên Hội đồng quản trị, Ban kiểm soát.'
    ),

    articleHeading('Điều 14. Cổ phần ưu đãi hoàn lại và quyền của cổ đông sở hữu'),
    bodyPara(
      '1. Cổ phần ưu đãi hoàn lại là loại cổ phần mà Công ty hoàn trả vốn góp theo yêu cầu của chủ sở hữu hoặc theo điều kiện đã ghi nhận trên cổ phiếu.'
    ),
    bodyPara(
      '2. Cổ đông sở hữu cổ phần ưu đãi hoàn lại có các quyền như cổ đông phổ thông, ngoại trừ quyền biểu quyết, dự họp Đại hội đồng cổ đông và quyền đề cử vào Hội đồng quản trị, Ban kiểm soát.'
    ),

    articleHeading('Điều 15. Cổ phiếu'),
    bodyPara(
      '1. Cổ phiếu là chứng chỉ do Công ty phát hành, bút toán ghi sổ hoặc dữ liệu điện tử xác nhận quyền sở hữu một hoặc một số cổ phần, gồm loại ghi tên hoặc không ghi tên.'
    ),
    bodyPara(
      '2. Sai sót về hình thức hoặc nội dung do Công ty phát hành không làm ảnh hưởng tới quyền lợi hợp pháp của chủ sở hữu; Chủ tịch Hội đồng quản trị và Giám đốc (Tổng giám đốc) liên đới chịu trách nhiệm nếu gây thiệt hại cho Công ty.'
    ),
    bodyPara(
      '3. Khi cổ phiếu bị mất, hư hỏng hoặc tiêu hủy, cổ đông được quyền đề nghị cấp lại. Đối với cổ phiếu có tổng mệnh giá trên 10.000.000 đồng, người đại diện theo pháp luật có thể yêu cầu cổ đông đăng thông báo mất và sau 15 ngày kể từ ngày đăng thông báo mới thực hiện cấp lại.'
    ),

    articleHeading('Điều 16. Sổ đăng ký cổ đông'),
    bodyPara(
      '1. Ngay khi được cấp Giấy chứng nhận đăng ký doanh nghiệp, Công ty lập và cập nhật Sổ đăng ký cổ đông dưới dạng bản giấy, tập dữ liệu điện tử hoặc kết hợp cả hai.'
    ),
    bodyPara(
      '2. Sổ đăng ký cổ đông được lưu tại trụ sở chính hoặc tại tổ chức lưu ký chứng khoán có thẩm quyền; cổ đông có quyền kiểm tra, trích lục hoặc sao chụp trong giờ làm việc.'
    ),

    articleHeading('Điều 17. Chào bán cổ phần'),
    bodyPara(
      '1. Chào bán cổ phần là hoạt động tăng thêm số cổ phần được quyền phát hành và bán ra để tăng vốn điều lệ.'
    ),
    bodyPara(
      '2. Công ty có thể chào bán cho cổ đông hiện hữu, chào bán riêng lẻ hoặc chào bán ra công chúng (trường hợp công ty đại chúng, niêm yết thực hiện theo pháp luật chứng khoán).'
    ),
    bodyPara(
      '3. Trong thời hạn 10 ngày kể từ ngày kết thúc đợt chào bán, Công ty phải đăng ký thay đổi vốn điều lệ với cơ quan đăng ký kinh doanh.'
    ),

    articleHeading('Điều 18. Chuyển nhượng cổ phần'),
    bodyPara(
      '1. Cổ phần được tự do chuyển nhượng trừ trường hợp hạn chế đối với cổ đông sáng lập trong 03 năm đầu hoặc điều kiện hạn chế ghi rõ trên cổ phiếu.'
    ),
    bodyPara(
      '2. Việc chuyển nhượng thực hiện qua hợp đồng có chữ ký hai bên (hoặc người được ủy quyền) hoặc giao dịch qua thị trường chứng khoán theo quy định.'
    ),
    bodyPara(
      '3. Khi cổ đông cá nhân qua đời, người thừa kế hợp pháp trở thành cổ đông Công ty; nếu không có người thừa kế hoặc bị truất/từ chối quyền thừa kế thì xử lý theo Bộ luật Dân sự.'
    ),
    bodyPara(
      '4. Cổ đông có quyền tặng cho hoặc dùng cổ phần để thanh toán nghĩa vụ nợ; bên nhận trở thành cổ đông từ thời điểm thông tin được ghi nhận vào Sổ đăng ký cổ đông. Công ty phải cập nhật thay đổi trong Sổ đăng ký cổ đông trong vòng 24 giờ kể từ khi nhận đủ hồ sơ yêu cầu hợp lệ.'
    ),

    articleHeading('Điều 19. Thanh toán cổ phần đã đăng ký mua khi thành lập doanh nghiệp'),
    bodyPara(
      '1. Cổ đông phải thanh toán đủ số cổ phần đăng ký mua trong 90 ngày kể từ ngày cấp Giấy chứng nhận đăng ký doanh nghiệp (không tính thời gian vận chuyển, nhập khẩu, sang tên tài sản góp vốn). Hội đồng quản trị có trách nhiệm đôn đốc và giám sát việc góp vốn.'
    ),
    bodyPara(
      '2. Trong thời hạn góp vốn 90 ngày, số phiếu biểu quyết của cổ đông tính theo số cổ phần phổ thông đã đăng ký mua.'
    ),
    bodyPara(
      '3. Hết thời hạn trên, cổ đông chưa thanh toán đương nhiên chấm dứt tư cách cổ đông; cổ đông chỉ góp một phần chỉ hưởng quyền tương ứng số đã góp và không được chuyển nhượng quyền mua phần chưa góp. Phần chưa thanh toán coi là cổ phần chưa bán thuộc quyền chào bán của Hội đồng quản trị. Trong 30 ngày tiếp theo, nếu chưa bán hết số cổ phần này, Công ty phải đăng ký điều chỉnh giảm vốn điều lệ tương ứng số đã thanh toán đủ và cập nhật cổ đông sáng lập.'
    ),
    bodyPara(
      '4. Cổ đông chưa góp đủ vẫn chịu trách nhiệm tài chính tương ứng tổng mệnh giá đã đăng ký đối với các nghĩa vụ phát sinh trước ngày điều chỉnh vốn; thành viên Hội đồng quản trị và người đại diện theo pháp luật liên đới bồi thường nếu vi phạm nghĩa vụ giám sát và đăng ký điều chỉnh.'
    ),
    bodyPara(
      '5. Nhà đầu tư góp vốn sau thời điểm thành lập trở thành cổ đông kể từ khi hoàn tất thanh toán và được ghi thông tin vào Sổ đăng ký cổ đông.'
    ),

    articleHeading('Điều 20. Mua cổ phần, trái phiếu'),
    bodyPara(
      'Cổ phần và trái phiếu của Công ty có thể được thanh toán đủ một lần bằng Đồng Việt Nam, ngoại tệ tự do chuyển đổi, vàng, quyền sử dụng đất, quyền sở hữu trí tuệ, công nghệ, bí quyết kỹ thuật hoặc tài sản hợp pháp khác.'
    ),

    articleHeading('Điều 21. Mua lại cổ phần theo yêu cầu của cổ đông'),
    bodyPara(
      '1. Cổ đông biểu quyết phản đối nghị quyết về tổ chức lại Công ty hoặc thay đổi quyền, nghĩa vụ cổ đông trong Điều lệ có quyền gửi văn bản yêu cầu Công ty mua lại cổ phần của mình trong vòng 10 ngày kể từ ngày nghị quyết được thông qua, ghi rõ thông tin cổ đông, số lượng, giá đề nghị và lý do.'
    ),
    bodyPara(
      '2. Công ty phải thực hiện mua lại trong 90 ngày kể từ ngày nhận yêu cầu theo giá thị trường hoặc nguyên tắc định giá của Điều lệ. Nếu không thống nhất giá, Công ty giới thiệu ít nhất 03 tổ chức thẩm định giá để cổ đông chọn một đơn vị làm kết quả quyết định cuối cùng.'
    ),

    articleHeading('Điều 22. Mua lại cổ phần theo quyết định của Công ty'),
    bodyPara(
      'Công ty được quyền mua lại tối đa 30% tổng số cổ phần phổ thông đã bán, một phần hoặc toàn bộ cổ phần ưu đãi cổ tức đã bán theo nguyên tắc:'
    ),
    subItemPara(
      '1. Hội đồng quản trị quyết định mua lại không quá 10% tổng số cổ phần từng loại đã bán trong mỗi 12 tháng; vượt tỷ lệ này phải do Đại hội đồng cổ đông quyết định.'
    ),
    subItemPara(
      '2. Giá mua lại do Hội đồng quản trị ấn định: không cao hơn giá thị trường đối với cổ phần phổ thông và không thấp hơn giá thị trường đối với các loại cổ phần khác (trừ khi hai bên có thỏa thuận khác).'
    ),
    subItemPara(
      '3. Khi mua lại tương ứng theo tỷ lệ sở hữu của từng cổ đông, Công ty phải gửi thông báo bảo đảm tới mọi cổ đông trong vòng 30 ngày kể từ ngày có quyết định; cổ đông đồng ý bán gửi văn bản chào bán trong 30 ngày kể từ ngày thông báo.'
    ),

    articleHeading('Điều 23. Điều kiện thanh toán và xử lý cổ phần được mua lại'),
    bodyPara(
      '1. Công ty chỉ được chi tiền thanh toán cổ phần mua lại khi bảo đảm vẫn thanh toán đủ toàn bộ nợ và nghĩa vụ tài sản khác ngay sau khi thanh toán.'
    ),
    bodyPara(
      '2. Cổ phần đã mua lại trở thành cổ phần chưa bán; trong thời hạn 10 ngày kể từ ngày thanh toán xong, Công ty phải làm thủ tục đăng ký giảm vốn điều lệ tương ứng tổng mệnh giá số cổ phần mua lại.'
    ),
    bodyPara(
      '3. Cổ phiếu đại diện số cổ phần mua lại phải được tiêu hủy ngay sau khi thanh toán đủ; Chủ tịch Hội đồng quản trị và Giám đốc (Tổng giám đốc) liên đới chịu trách nhiệm nếu chậm hoặc không tiêu hủy.'
    ),
    bodyPara(
      '4. Nếu tổng tài sản theo sổ kế toán giảm quá 10% sau khi thanh toán mua lại, Công ty phải thông báo tới toàn bộ chủ nợ trong vòng 15 ngày.'
    ),

    articleHeading('Điều 24. Trả cổ tức'),
    bodyPara('1. Cổ tức của cổ phần ưu đãi chi trả theo điều kiện riêng của từng loại cổ phần.'),
    bodyPara(
      '2. Cổ tức cổ phần phổ thông được trích từ lợi nhuận giữ lại sau khi Công ty đã hoàn thành nghĩa vụ thuế, trích lập đủ các quỹ và bù đắp lỗ lũy kế, đồng thời bảo đảm khả năng thanh toán đủ các khoản nợ đến hạn sau chi trả.'
    ),
    bodyPara(
      '3. Cổ tức có thể thanh toán bằng tiền mặt (Đồng Việt Nam), bằng cổ phần hoặc bằng tài sản hợp pháp khác.'
    ),
    bodyPara(
      '4. Cổ tức phải chi trả hết trong vòng 06 tháng kể từ ngày bế mạc Đại hội đồng cổ đông thường niên. Hội đồng quản trị chốt danh sách cổ đông chậm nhất 30 ngày và gửi thông báo trả cổ tức chậm nhất 15 ngày trước ngày thanh toán, nêu rõ tên Công ty, thông tin cổ đông, số cổ phần, mức và tổng cổ tức, thời điểm, phương thức chi trả cùng chữ ký Chủ tịch Hội đồng quản trị và người đại diện theo pháp luật.'
    ),
    bodyPara(
      '5. Nếu cổ đông chuyển nhượng cổ phần trong khoảng thời gian giữa ngày chốt danh sách và ngày chi trả thì người chuyển nhượng vẫn là người thụ hưởng cổ tức.'
    ),
    bodyPara(
      '6. Chi trả cổ tức bằng cổ phần không phải thực hiện thủ tục chào bán nhưng Công ty phải đăng ký tăng vốn điều lệ tương ứng trong vòng 10 ngày kể từ khi hoàn tất chi trả.'
    ),

    articleHeading('Điều 25. Thu hồi tiền thanh toán cổ phần mua lại hoặc cổ tức'),
    bodyPara(
      'Trường hợp Công ty thanh toán cổ phần mua lại hoặc chia cổ tức không đủ điều kiện theo quy định pháp luật, cổ đông có nghĩa vụ hoàn trả toàn bộ tiền hoặc tài sản đã nhận; nếu cổ đông không hoàn trả được thì các thành viên Hội đồng quản trị cùng liên đới chịu trách nhiệm về nợ và nghĩa vụ tài sản của Công ty trong phạm vi giá trị chưa thu hồi.'
    )
  );

  // ==================== CHƯƠNG III: CƠ CẤU TỔ CHỨC CÔNG TY ====================
  blocks.push(
    chapterHeading('CHƯƠNG III', 'Cơ Cấu Tổ Chức Công Ty'),

    articleHeading('Điều 26. Cơ cấu tổ chức quản lý Công ty cổ phần'),
    wPara([{ text: 'Cơ cấu tổ chức quản lý của Công ty gồm có:', size: 26 }], {
      align: 'left',
      spaceBefore: 30,
      spaceAfter: 35,
    }),
    wPara([{ text: '- Đại hội đồng cổ đông;', size: 26 }], {
      align: 'left',
      spaceBefore: 20,
      spaceAfter: 25,
    }),
    wPara([{ text: '- Hội đồng quản trị gồm:', size: 26 }], {
      align: 'left',
      spaceBefore: 20,
      spaceAfter: 25,
    }),
    wPara([{ text: '{#thanh_vien_hdqt}', size: 22 }], { spaceBefore: 0, spaceAfter: 0 }),
    wPara([{ text: 'Ông/bà {{ho_ten_hoa}}', size: 26 }], {
      align: 'left',
      leftIndent: 567,
      spaceBefore: 20,
      spaceAfter: 25,
    }),
    wPara([{ text: '{/thanh_vien_hdqt}', size: 22 }], { spaceBefore: 0, spaceAfter: 10 }),
    wPara([{ text: '- {{ndd_chuc_danh}}: Ông/bà {{ndd_ho_ten_hoa}}', size: 26 }], {
      align: 'left',
      spaceBefore: 25,
      spaceAfter: 25,
    }),
    wPara([{ text: '- Chủ tịch Hội đồng quản trị: Ông/bà {{chu_tich_hoi_dong_hoa}}', size: 26 }], {
      align: 'left',
      spaceBefore: 25,
      spaceAfter: 60,
    }),

    articleHeading('Điều 27. Đại hội đồng cổ đông'),
    bodyPara(
      '1. Đại hội đồng cổ đông bao gồm toàn bộ cổ đông có quyền biểu quyết và là cơ quan quyết định cao nhất của Công ty.'
    ),
    bodyPara('2. Đại hội đồng cổ đông thực hiện các quyền và nhiệm vụ trọng yếu sau:'),
    subItemPara('a) Phê duyệt định hướng chiến lược phát triển của Công ty;'),
    subItemPara('b) Quyết định cơ cấu loại cổ phần, tổng số cổ phần được quyền chào bán và mức cổ tức hằng năm;'),
    subItemPara('c) Bầu, miễn nhiệm, bãi nhiệm thành viên Hội đồng quản trị và Kiểm soát viên (nếu có);'),
    subItemPara(
      'd) Chấp thuận giao dịch đầu tư hoặc bán tài sản có giá trị từ 35% tổng giá trị tài sản trở lên theo báo cáo tài chính gần nhất;'
    ),
    subItemPara('đ) Sửa đổi, bổ sung Điều lệ Công ty; phê duyệt báo cáo tài chính hằng năm;'),
    subItemPara('e) Quyết định mua lại trên 10% tổng số cổ phần đã bán mỗi loại; xử lý vi phạm của thành viên Hội đồng quản trị, Kiểm soát viên;'),
    subItemPara('g) Quyết định tổ chức lại hoặc giải thể Công ty; phê duyệt tổng ngân sách thù lao, thưởng của Hội đồng quản trị và Ban kiểm soát;'),
    subItemPara(
      'h) Ban hành quy chế quản trị nội bộ, quy chế hoạt động Hội đồng quản trị và Ban kiểm soát; lựa chọn tổ chức kiểm toán độc lập khi cần thiết và thực hiện các thẩm quyền khác theo luật định.'
    ),

    articleHeading('Điều 28. Hội đồng quản trị'),
    bodyPara(
      '1. Hội đồng quản trị là cơ quan quản trị Công ty, nhân danh Công ty quyết định mọi vấn đề quản trị không thuộc thẩm quyền riêng của Đại hội đồng cổ đông.'
    ),
    bodyPara(
      '2. Hội đồng quản trị có thẩm quyền hoạch định chiến lược, kế hoạch kinh doanh hằng năm; đề xuất loại và số lượng cổ phần chào bán; quyết định bán cổ phần chưa bán, huy động vốn, định giá cổ phần và trái phiếu; mua lại cổ phần theo thẩm quyền; phê duyệt phương án đầu tư, phát triển thị trường và công nghệ; thông qua hợp đồng mua bán, vay, cho vay từ 35% tổng tài sản không thuộc thẩm quyền Đại hội đồng cổ đông; bầu, miễn nhiệm Chủ tịch Hội đồng quản trị; bổ nhiệm, miễn nhiệm, ký hợp đồng và ấn định đãi ngộ cho Giám đốc (Tổng giám đốc) cùng cán bộ quản lý chủ chốt; giám sát điều hành hằng ngày; quyết định cơ cấu bộ máy, quy chế nội bộ, mở chi nhánh, văn phòng đại diện, góp vốn vào doanh nghiệp khác; triệu tập và chuẩn bị tài liệu họp Đại hội đồng cổ đông; trình báo cáo tài chính, phương án chia cổ tức, xử lý lỗ hoặc kiến nghị tổ chức lại, giải thể Công ty.'
    ),
    bodyPara(
      '3. Hội đồng quản trị ban hành nghị quyết bằng biểu quyết trực tiếp tại cuộc họp hoặc lấy ý kiến bằng văn bản; mỗi thành viên có một phiếu biểu quyết.'
    ),
    bodyPara(
      '4. Thành viên tán thành nghị quyết trái pháp luật hoặc trái Điều lệ gây thiệt hại cho Công ty phải liên đới bồi thường; thành viên phản đối được miễn trừ trách nhiệm và cổ đông có quyền khởi kiện yêu cầu Tòa án hủy bỏ nghị quyết đó.'
    ),

    articleHeading('Điều 29. Chủ tịch Hội đồng quản trị'),
    bodyPara('1. Chủ tịch Hội đồng quản trị do Hội đồng quản trị bầu, miễn nhiệm hoặc bãi nhiệm trong số các thành viên.'),
    bodyPara(
      '2. Trường hợp Công ty trở thành công ty đại chúng hoặc thuộc diện pháp luật cấm kiêm nhiệm, Chủ tịch Hội đồng quản trị không được đồng thời giữ chức Giám đốc (Tổng giám đốc).'
    ),
    bodyPara(
      '3. Chủ tịch Hội đồng quản trị lập kế hoạch hoạt động, triệu tập và chủ tọa cuộc họp Hội đồng quản trị, tổ chức ban hành và giám sát việc thi hành nghị quyết, đồng thời làm chủ tọa các kỳ họp Đại hội đồng cổ đông.'
    ),
    bodyPara(
      '4. Khi vắng mặt hoặc không thể thực hiện nhiệm vụ, Chủ tịch phải ủy quyền bằng văn bản cho một thành viên khác. Nếu không có ủy quyền hoặc Chủ tịch mất khả năng hành vi, qua đời, bị cấm đảm nhiệm chức vụ, các thành viên còn lại bầu một người tạm giữ chức Chủ tịch theo nguyên tắc đa số.'
    ),
    bodyPara(
      '5. Hội đồng quản trị có thể bổ nhiệm Thư ký Công ty để hỗ trợ tổ chức cuộc họp, ghi chép biên bản, bảo đảm tuân thủ quản trị doanh nghiệp và duy trì quan hệ cổ đông.'
    ),

    articleHeading('Điều 30. Giám đốc (Tổng Giám đốc)'),
    bodyPara('1. Hội đồng quản trị bổ nhiệm một thành viên hoặc thuê cá nhân có năng lực đảm nhiệm vị trí Giám đốc (Tổng giám đốc) với nhiệm kỳ tối đa 05 năm và có thể tái bổ nhiệm không hạn chế.'),
    bodyPara(
      '2. Giám đốc (Tổng giám đốc) chịu trách nhiệm điều hành hoạt động kinh doanh thường nhật dưới sự giám sát của Hội đồng quản trị và chịu trách nhiệm trước pháp luật về kết quả điều hành.'
    ),
    bodyPara(
      '3. Quyền và nghĩa vụ chủ yếu gồm: quyết định các công việc kinh doanh hằng ngày ngoài thẩm quyền Hội đồng quản trị; triển khai nghị quyết Hội đồng quản trị, kế hoạch kinh doanh và dự án đầu tư; đề xuất cơ cấu tổ chức, quy chế nội bộ, phương án phân phối lợi nhuận hoặc xử lý lỗ; bổ nhiệm, miễn nhiệm chức danh quản lý cấp dưới; tuyển dụng và quyết định tiền lương người lao động.'
    ),
    bodyPara(
      '4. Nếu điều hành trái pháp luật, Điều lệ hoặc nghị quyết Hội đồng quản trị gây thiệt hại thì Giám đốc (Tổng giám đốc) phải bồi thường cho Công ty.'
    ),
    bodyPara(
      '5. Tiêu chuẩn bổ nhiệm: có đủ năng lực hành vi dân sự, không thuộc nhóm bị cấm quản lý doanh nghiệp theo Luật Doanh nghiệp, có chuyên môn và kinh nghiệm quản trị phù hợp.'
    ),

    articleHeading('Điều 31. Tiền lương, thù lao, thưởng và lợi ích khác của người quản lý'),
    bodyPara(
      '1. Công ty trả thù lao, thưởng cho thành viên Hội đồng quản trị và trả lương, thưởng cho Giám đốc (Tổng giám đốc) cùng người quản lý khác gắn với hiệu quả hoạt động.'
    ),
    bodyPara(
      '2. Tổng mức thù lao, thưởng của Hội đồng quản trị do Đại hội đồng cổ đông quyết định tại kỳ họp thường niên; các thành viên được thanh toán công tác phí hợp lý. Tiền lương, thưởng của Giám đốc (Tổng giám đốc) do Hội đồng quản trị phê duyệt.'
    ),
    bodyPara(
      '3. Các khoản chi lương, thù lao nêu trên được hạch toán vào chi phí hợp lý theo luật thuế thu nhập doanh nghiệp, trình bày thành mục riêng trên báo cáo tài chính năm và báo cáo Đại hội đồng cổ đông.'
    ),

    articleHeading('Điều 32. Trách nhiệm của người quản lý Công ty'),
    bodyPara(
      '1. Thành viên Hội đồng quản trị, Giám đốc (Tổng giám đốc) và người quản lý khác phải thực thi nhiệm vụ trung thực, cẩn trọng, tuân thủ pháp luật và Điều lệ; đặt lợi ích hợp pháp của Công ty và cổ đông lên hàng đầu; không lợi dụng chức vụ, bí quyết hay cơ hội kinh doanh để tư lợi; và kê khai kịp thời, đầy đủ các lợi ích liên quan theo Luật Doanh nghiệp.'
    ),
    bodyPara(
      '2. Người vi phạm phải chịu trách nhiệm cá nhân hoặc liên đới hoàn trả lợi ích bất hợp pháp và bồi thường toàn bộ tổn thất gây ra cho Công ty và bên thứ ba.'
    ),

    articleHeading('Điều 33. Thẩm quyền triệu tập họp Đại hội đồng cổ đông'),
    bodyPara(
      '1. Đại hội đồng cổ đông họp thường niên mỗi năm một lần trong thời hạn 04 tháng kể từ ngày kết thúc năm tài chính (có thể gia hạn theo quyết định Hội đồng quản trị nhưng tối đa không quá 06 tháng) tại địa điểm trên lãnh thổ Việt Nam, và có thể họp bất thường khi cần.'
    ),
    bodyPara(
      '2. Cuộc họp thường niên xem xét thông qua kế hoạch kinh doanh hằng năm, báo cáo tài chính, báo cáo quản trị của Hội đồng quản trị, báo cáo của Ban kiểm soát (nếu có), mức chi trả cổ tức và các vấn đề thuộc thẩm quyền.'
    ),
    bodyPara(
      '3. Hội đồng quản trị triệu tập họp bất thường khi cần thiết vì lợi ích Công ty, khi số lượng thành viên Hội đồng quản trị hoặc Ban kiểm soát giảm dưới mức tối thiểu, hoặc theo yêu cầu hợp lệ của Ban kiểm soát hay cổ đông/nhóm cổ đông sở hữu từ 5% cổ phần phổ thông trở lên trong vòng 30 ngày kể từ ngày phát sinh sự kiện hoặc nhận yêu cầu.'
    ),
    bodyPara(
      '4. Nếu Hội đồng quản trị không triệu tập đúng hạn thì Ban kiểm soát (nếu có) triệu tập trong 30 ngày tiếp theo; trường hợp Ban kiểm soát cũng không thực hiện thì nhóm cổ đông đủ điều kiện có quyền thay mặt Công ty triệu tập. Mọi chi phí triệu tập hợp lệ do Công ty chi trả.'
    ),
    bodyPara(
      '5. Người triệu tập có trách nhiệm lập danh sách cổ đông dự họp, giải quyết khiếu nại liên quan, chuẩn bị chương trình, tài liệu, dự thảo nghị quyết, thông tin ứng viên bầu cử, ấn định thời gian địa điểm và gửi thông báo mời họp.'
    ),

    articleHeading('Điều 34. Điều kiện tiến hành họp Đại hội đồng cổ đông'),
    bodyPara('1. Cuộc họp lần thứ nhất hợp lệ khi cổ đông tham dự đại diện trên 50% tổng số phiếu biểu quyết.'),
    bodyPara(
      '2. Nếu lần thứ nhất không đủ túc số, thông báo họp lần thứ hai gửi trong vòng 30 ngày kể từ ngày dự định lần một và cuộc họp hợp lệ khi đại diện từ 33% tổng số phiếu biểu quyết trở lên.'
    ),
    bodyPara(
      '3. Nếu lần thứ hai tiếp tục không đủ điều kiện, thông báo họp lần thứ ba gửi trong vòng 20 ngày kể từ ngày dự định lần hai và cuộc họp lần ba được tiến hành không phụ thuộc tổng số phiếu biểu quyết tham dự.'
    ),
    bodyPara('4. Chỉ Đại hội đồng cổ đông mới có thẩm quyền sửa đổi chương trình họp đã phát hành kèm giấy mời.'),

    articleHeading('Điều 35. Thể thức tiến hành họp và biểu quyết tại Đại hội đồng cổ đông'),
    bodyPara(
      '1. Trước giờ khai mạc phải tổ chức đăng ký cổ đông dự họp. Cổ đông đến muộn vẫn được đăng ký và biểu quyết các nội dung tiếp theo mà không làm thay đổi hiệu lực các nội dung đã thông qua trước đó.'
    ),
    bodyPara(
      '2. Chủ tịch Hội đồng quản trị làm chủ tọa (hoặc ủy quyền thành viên khác; nếu vắng mặt thì các thành viên còn lại bầu theo đa số). Trường hợp cuộc họp do chủ thể khác triệu tập thì người triệu tập điều hành bầu chủ tọa. Chủ tọa cử thư ký cuộc họp và Đại hội bầu ban kiểm phiếu.'
    ),
    bodyPara(
      '3. Chương trình, thời lượng thảo luận được thông qua ngay phiên khai mạc. Đại hội thảo luận và biểu quyết từng nội dung theo ba phương án: tán thành, không tán thành và không có ý kiến; kết quả kiểm phiếu công bố ngay trước khi bế mạc.'
    ),
    bodyPara(
      '4. Chủ tọa có quyền áp dụng biện pháp bảo đảm trật tự, an ninh và quyền hoãn cuộc họp tối đa 03 ngày làm việc nếu địa điểm không đủ chỗ ngồi, phương tiện thông tin không bảo đảm hoặc có hành vi gây rối cản trở cuộc họp công bằng. Nếu chủ tọa hoãn trái quy định, Đại hội bầu người thay thế tiếp tục điều hành.'
    ),

    articleHeading('Điều 36. Danh sách cổ đông có quyền dự họp Đại hội đồng cổ đông'),
    bodyPara(
      '1. Danh sách cổ đông dự họp lập căn cứ theo Sổ đăng ký cổ đông không quá 10 ngày trước ngày gửi thông báo mời họp, thể hiện đầy đủ họ tên/tên tổ chức, giấy tờ pháp lý, địa chỉ liên lạc, số lượng cổ phần từng loại và ngày đăng ký.'
    ),
    bodyPara(
      '2. Cổ đông có quyền kiểm tra, sao lục thông tin về tên và địa chỉ trong danh sách và yêu cầu đính chính sai sót; người quản lý phải cập nhật kịp thời và bồi thường nếu chậm trễ hoặc cung cấp sai.'
    ),

    articleHeading('Điều 37. Chương trình và nội dung họp Đại hội đồng cổ đông'),
    bodyPara(
      '1. Người triệu tập soạn thảo chương trình họp. Cổ đông hoặc nhóm cổ đông nắm giữ từ 5% tổng cổ phần phổ thông trở lên được kiến nghị bổ sung nội dung bằng văn bản gửi tối thiểu 03 ngày làm việc trước ngày khai mạc.'
    ),
    bodyPara(
      '2. Người triệu tập chỉ được từ chối kiến nghị nếu gửi quá hạn, thiếu thông tin theo quy định hoặc nội dung ngoài thẩm quyền Đại hội đồng cổ đông và phải trả lời bằng văn bản nêu rõ lý do chậm nhất 02 ngày làm việc trước khi khai mạc. Các kiến nghị hợp lệ được đưa vào dự thảo chương trình để Đại hội biểu quyết thông qua.'
    ),

    articleHeading('Điều 38. Mời họp Đại hội đồng cổ đông'),
    bodyPara(
      '1. Thông báo mời họp phải gửi đến tất cả cổ đông có quyền dự họp chậm nhất 21 ngày trước ngày khai mạc bằng phương thức bảo đảm tới địa chỉ liên lạc đã đăng ký, đồng thời đăng trên trang thông tin điện tử Công ty (nếu có).'
    ),
    bodyPara(
      '2. Giấy mời ghi rõ tên, mã số doanh nghiệp, trụ sở Công ty, thông tin cổ đông, thời gian, địa điểm họp và đính kèm chương trình, tài liệu, dự thảo nghị quyết cùng phiếu biểu quyết (hoặc dẫn rõ đường dẫn tải tài liệu trên website Công ty).'
    ),

    articleHeading('Điều 39. Hình thức thông qua nghị quyết Đại hội đồng cổ đông'),
    bodyPara('1. Đại hội đồng cổ đông ban hành nghị quyết bằng biểu quyết trực tiếp tại cuộc họp hoặc lấy ý kiến cổ đông bằng văn bản.'),
    bodyPara(
      '2. Các vấn đề trọng đại gồm sửa đổi Điều lệ, định hướng phát triển, cơ cấu loại cổ phần, bầu/miễn nhiệm Hội đồng quản trị và Ban kiểm soát, đầu tư hoặc bán tài sản từ 35% tổng tài sản trở lên, thông qua báo cáo tài chính hằng năm và tổ chức lại, giải thể Công ty phải được thông qua bằng biểu quyết tại cuộc họp.'
    ),

    articleHeading('Điều 40. Biên bản họp Đại hội đồng cổ đông'),
    bodyPara(
      '1. Mọi cuộc họp Đại hội đồng cổ đông đều phải lập biên bản bằng tiếng Việt (có thể kèm bản tiếng nước ngoài và bản ghi âm/điện tử), ghi đầy đủ thông tin doanh nghiệp, thời gian, địa điểm, chương trình, chủ tọa, thư ký, diễn biến thảo luận, số cổ đông và tổng phiếu dự họp, tỷ lệ tán thành/không tán thành/không ý kiến cho từng vấn đề, danh mục nội dung thông qua và chữ ký chủ tọa, thư ký.'
    ),
    bodyPara(
      '2. Biên bản phải hoàn thành và thông qua trước khi bế mạc; trường hợp chủ tọa hoặc thư ký từ chối ký thì biên bản vẫn có hiệu lực nếu toàn bộ thành viên Hội đồng quản trị dự họp khác cùng ký xác nhận và ghi rõ sự việc.'
    ),
    bodyPara(
      '3. Biên bản họp và nghị quyết phải gửi đến tất cả cổ đông (hoặc đăng trên website Công ty đối với biên bản kiểm phiếu) trong thời hạn 15 ngày kể từ ngày kết thúc cuộc họp và lưu giữ lâu dài tại trụ sở chính. Nếu bản tiếng Việt và bản tiếng nước ngoài có khác biệt thì áp dụng bản tiếng Việt.'
    ),

    articleHeading('Điều 41. Biên bản họp Hội đồng quản trị'),
    bodyPara(
      '1. Cuộc họp Hội đồng quản trị phải được lập biên bản bằng tiếng Việt (có thể lập thêm bản tiếng nước ngoài), phản ánh đầy đủ thông tin Công ty, thời gian, địa điểm, danh sách thành viên dự họp và vắng mặt, nội dung thảo luận, kết quả biểu quyết từng thành viên, quyết định thông qua và chữ ký chủ tọa cùng người ghi biên bản.'
    ),
    bodyPara(
      '2. Nếu chủ tọa hoặc người ghi biên bản từ chối ký thì biên bản vẫn có hiệu lực khi được tất cả thành viên Hội đồng quản trị tham dự còn lại thống nhất ký tên; người từ chối ký chịu trách nhiệm cá nhân về thiệt hại gây ra.'
    ),
    bodyPara('3. Biên bản và tài liệu cuộc họp được bảo quản tại trụ sở chính Công ty; bản tiếng Việt có giá trị ưu tiên áp dụng.'),

    articleHeading('Điều 42. Hợp đồng, giao dịch phải được Đại hội đồng cổ đông hoặc Hội đồng quản trị chấp thuận'),
    bodyPara(
      '1. Hợp đồng, giao dịch giữa Công ty với cổ đông hoặc đại diện cổ đông tổ chức nắm giữ trên 10% cổ phần phổ thông, thành viên Hội đồng quản trị, Giám đốc (Tổng giám đốc), người có liên quan của họ hoặc doanh nghiệp thuộc diện phải kê khai theo Luật Doanh nghiệp phải được chấp thuận trước khi ký kết.'
    ),
    bodyPara(
      '2. Hội đồng quản trị chấp thuận các giao dịch có giá trị dưới 35% tổng giá trị tài sản theo báo cáo tài chính gần nhất trong thời hạn 15 ngày kể từ khi nhận thông báo và dự thảo; thành viên có lợi ích liên quan không được biểu quyết.'
    ),
    bodyPara(
      '3. Đại hội đồng cổ đông chấp thuận các giao dịch từ 35% tổng tài sản trở lên và các giao dịch vay, cho vay, bán tài sản vượt 10% tổng tài sản giữa Công ty với cổ đông nắm giữ từ 51% cổ phần có quyền biểu quyết trở lên hoặc người liên quan; cổ đông có lợi ích liên quan không tham gia biểu quyết.'
    ),
    bodyPara(
      '4. Giao dịch ký trái quy định trên bị Tòa án tuyên vô hiệu; cá nhân ký kết và các bên liên quan phải liên đới bồi thường thiệt hại, hoàn trả lợi ích thu được và Công ty phải công khai giao dịch theo pháp luật.'
    ),

    articleHeading('Điều 43. Trình báo cáo hằng năm'),
    bodyPara(
      '1. Kết thúc năm tài chính, Hội đồng quản trị trình Đại hội đồng cổ đông báo cáo kết quả kinh doanh, báo cáo tài chính (đã kiểm toán nếu thuộc diện bắt buộc), báo cáo đánh giá công tác quản lý điều hành và báo cáo thẩm định của Ban kiểm soát (nếu có).'
    ),
    bodyPara(
      '2. Các báo cáo tài chính và quản trị gửi Ban kiểm soát thẩm định chậm nhất 30 ngày và lưu tại trụ sở chính chậm nhất 10 ngày trước ngày khai mạc Đại hội đồng cổ đông thường niên. Cổ đông sở hữu cổ phần liên tục từ 01 năm trở lên có quyền tự mình hoặc cùng luật sư, kế toán viên, kiểm toán viên hành nghề xem xét trực tiếp.'
    ),

    articleHeading('Điều 44. Ban Kiểm soát'),
    bodyPara(
      'Trường hợp Công ty có từ 11 cổ đông trở lên và các cổ đông là tổ chức nắm giữ từ 50% tổng số cổ phần trở lên (và không áp dụng mô hình Ủy ban kiểm toán thuộc Hội đồng quản trị), Công ty thành lập Ban kiểm soát. Cơ cấu, tiêu chuẩn, quyền, nghĩa vụ và chế độ làm việc của Kiểm soát viên thực hiện theo các Điều 168 đến 174 của Luật Doanh nghiệp.'
    ),

    articleHeading('Điều 45. Công khai thông tin Công ty cổ phần'),
    bodyPara(
      '1. Công ty nộp báo cáo tài chính năm đã được Đại hội đồng cổ đông thông qua đến các cơ quan nhà nước có thẩm quyền đúng kỳ hạn kế toán và thuế.'
    ),
    bodyPara(
      '2. Công ty công bố trên trang thông tin điện tử (nếu có) Điều lệ, lý lịch và kinh nghiệm thành viên Hội đồng quản trị, Kiểm soát viên, Giám đốc (Tổng giám đốc), báo cáo tài chính hằng năm và báo cáo đánh giá hoạt động.'
    ),
    bodyPara(
      '3. Trường hợp có cổ đông là cá nhân hoặc tổ chức nước ngoài (đối với công ty chưa niêm yết), Công ty thông báo thông tin hoặc thay đổi thông tin cho cơ quan đăng ký kinh doanh chậm nhất 03 ngày làm việc kể từ ngày phát sinh. Nếu trở thành công ty đại chúng thì tuân thủ chế độ công bố thông tin theo pháp luật chứng khoán.'
    ),

    articleHeading('Điều 46. Chế độ lưu trữ tài liệu của Công ty'),
    bodyPara(
      'Công ty có nghĩa vụ lưu giữ tại trụ sở chính trong suốt thời hạn luật định các hồ sơ gồm: Điều lệ và bản sửa đổi, quy chế nội bộ, Sổ đăng ký cổ đông, Giấy chứng nhận đăng ký doanh nghiệp, văn bằng sở hữu công nghiệp, giấy phép kinh doanh, giấy tờ sở hữu tài sản, biên bản và nghị quyết Đại hội đồng cổ đông và Hội đồng quản trị, bản cáo bạch (nếu có), báo cáo Ban kiểm soát, kết luận thanh tra, kiểm toán, sổ sách và chứng từ kế toán cùng báo cáo tài chính hằng năm.'
    ),

    articleHeading('Điều 47. Nguyên tắc giải quyết tranh chấp'),
    bodyPara(
      '1. Mọi tranh chấp nội bộ giữa các cổ đông hoặc giữa cổ đông với Công ty trước hết được ưu tiên giải quyết bằng thương lượng và hòa giải trên tinh thần thiện chí.'
    ),
    bodyPara(
      '2. Nếu thương lượng không đạt kết quả, các bên có quyền đưa vụ việc ra Tòa án nhân dân có thẩm quyền giải quyết theo quy định của pháp luật.'
    )
  );

  // ==================== CHƯƠNG 4: THỐNG KÊ KẾ TOÁN TÀI CHÍNH - PHÂN PHỐI LỢI NHUẬN ====================
  blocks.push(
    chapterHeading('CHƯƠNG: 4', 'Thống kê kế toán tài chính - Phân phối lợi nhuận'),

    articleHeading('Điều 48. Lập và trình báo cáo tài chính hằng năm'),
    bodyPara(
      '1. Cuối mỗi năm tài chính, Hội đồng quản trị lập và trình Đại hội đồng cổ đông thông qua báo cáo kết quả sản xuất kinh doanh, báo cáo tài chính theo chuẩn mực kế toán Việt Nam, báo cáo quản trị điều hành và báo cáo thẩm định của Ban kiểm soát (nếu có).'
    ),
    bodyPara(
      '2. Tài liệu báo cáo hằng năm được gửi thẩm định chậm nhất 30 ngày và niêm yết lưu giữ tại trụ sở chính tối thiểu 10 ngày trước ngày khai mạc kỳ họp thường niên để cổ đông đủ điều kiện trực tiếp tra cứu.'
    ),

    articleHeading('Điều 49. Năm tài chính'),
    bodyPara(
      'Năm tài chính của Công ty tính từ ngày 01 tháng 01 dương lịch và kết thúc vào ngày 31 tháng 12 hằng năm.'
    ),
    bodyPara(
      'Năm tài chính đầu tiên bắt đầu từ ngày Công ty được cấp Giấy chứng nhận đăng ký doanh nghiệp cho đến hết ngày 31 tháng 12 của cùng năm.'
    ),

    articleHeading('Điều 50. Nguyên tắc phân phối lợi nhuận sau thuế và xử lý lỗ trong kinh doanh'),
    bodyPara('1. Đại hội đồng cổ đông quyết định tỷ lệ và hình thức chi trả cổ tức hằng năm từ lợi nhuận giữ lại hợp pháp.'),
    bodyPara('2. Hội đồng quản trị có thể quyết định tạm ứng cổ tức giữa kỳ phù hợp với dòng tiền và kết quả sinh lời thực tế; Công ty không trả lãi trên khoản cổ tức chưa nhận.'),
    bodyPara('3. Hội đồng quản trị có thể trình Đại hội đồng cổ đông phê duyệt chi trả một phần hoặc toàn bộ cổ tức bằng cổ phiếu.'),
    bodyPara(
      '4. Cổ tức tiền mặt được trả bằng Đồng Việt Nam trực tiếp hoặc chuyển khoản qua tài khoản ngân hàng do cổ đông đăng ký; Công ty được miễn trừ trách nhiệm nếu đã chuyển đúng thông tin cổ đông cung cấp. Hội đồng quản trị ra nghị quyết ấn định ngày chốt danh sách hưởng quyền cổ tức và các quyền liên quan.'
    ),
    bodyPara(
      '5. Xử lý lỗ trong kinh doanh: Trường hợp quyết toán năm tài chính phát sinh lỗ, Đại hội đồng cổ đông quyết định sử dụng quỹ dự trữ để bù đắp hoặc chuyển lỗ sang các năm tài chính kế tiếp theo quy định của pháp luật thuế trước khi phân phối lợi nhuận.'
    )
  );

  // ==================== CHƯƠNG 5: THÀNH LẬP, TỔ CHỨC LẠI, GIẢI THỂ ====================
  blocks.push(
    chapterHeading('CHƯƠNG: 5', 'Thành lập, Tổ chức lại, Giải thể'),

    articleHeading('Điều 51. Thành lập'),
    bodyPara(
      'Công ty chính thức thành lập sau khi bản Điều lệ này được các cổ đông sáng lập thông qua và được cơ quan đăng ký kinh doanh cấp Giấy chứng nhận đăng ký doanh nghiệp. Toàn bộ chi phí hợp lệ phục vụ việc thành lập Công ty được hạch toán vào chi phí của năm tài chính đầu tiên.'
    ),

    articleHeading('Điều 52. Chia, Tách, Hợp nhất, Sáp nhập, Chuyển đổi Công ty'),
    bodyPara(
      'Việc chia, tách, hợp nhất, sáp nhập hoặc chuyển đổi loại hình doanh nghiệp của Công ty được tiến hành trên cơ sở nghị quyết Đại hội đồng cổ đông và tuân thủ đầy đủ trình tự, thủ tục của Luật Doanh nghiệp.'
    ),

    articleHeading('Điều 53. Giải thể và thanh lý tài sản của Công ty'),
    bodyPara('1. Công ty bị giải thể trong các trường hợp sau:'),
    subItemPara('a) Hết thời hạn hoạt động ghi trong Điều lệ mà không có quyết định gia hạn;'),
    subItemPara('b) Theo nghị quyết, quyết định giải thể của Đại hội đồng cổ đông;'),
    subItemPara('c) Không duy trì đủ số lượng cổ đông tối thiểu trong 06 tháng liên tục mà không làm thủ tục chuyển đổi loại hình;'),
    subItemPara('d) Bị thu hồi Giấy chứng nhận đăng ký doanh nghiệp (trừ trường hợp Luật Quản lý thuế quy định khác).'),
    bodyPara(
      '2. Công ty chỉ được giải thể khi đã bảo đảm thanh toán toàn bộ các khoản nợ, nghĩa vụ tài sản và không trong quá trình giải quyết tranh chấp tại Tòa án hoặc Trọng tài. Người quản lý liên quan trong trường hợp bị thu hồi giấy chứng nhận cùng liên đới chịu trách nhiệm về các khoản nợ của doanh nghiệp.'
    )
  );

  // ==================== CHƯƠNG 6: ĐIỀU KHOẢN CUỐI CÙNG ====================
  blocks.push(
    chapterHeading('CHƯƠNG: 6', 'Điều khoản cuối cùng'),

    articleHeading('Điều 54. Trình tự, thủ tục giải thể doanh nghiệp và thanh lý tài sản Công ty'),
    bodyPara('Việc giải thể Công ty và thanh lý tài sản thực hiện theo trình tự sau:'),
    subItemPara(
      '1. Đại hội đồng cổ đông thông qua nghị quyết giải thể gồm tên, địa chỉ trụ sở, lý do giải thể, thời hạn và thủ tục thanh lý hợp đồng, thanh toán nợ, phương án giải quyết quyền lợi người lao động và chữ ký Chủ tịch Hội đồng quản trị.'
    ),
    subItemPara('2. Hội đồng quản trị trực tiếp tổ chức việc thanh lý tài sản Công ty.'),
    subItemPara(
      '3. Trong vòng 07 ngày làm việc kể từ ngày thông qua, nghị quyết và biên bản giải thể phải gửi cơ quan đăng ký kinh doanh, cơ quan thuế, người lao động, niêm yết công khai tại trụ sở, chi nhánh, văn phòng đại diện và đăng tải trên Cổng thông tin quốc gia; nếu còn nợ phải gửi kèm phương án giải quyết nợ cho từng chủ nợ.'
    ),
    subItemPara(
      '4. Các khoản nợ được ưu tiên thanh toán lần lượt theo thứ tự: (a) tiền lương, trợ cấp thôi việc, bảo hiểm xã hội, bảo hiểm y tế, bảo hiểm thất nghiệp và quyền lợi người lao động; (b) nợ thuế; (c) các khoản nợ khác.'
    ),
    subItemPara('5. Phần tài sản còn lại sau khi trừ chi phí giải thể và toàn bộ nợ được chia cho các cổ đông theo tỷ lệ sở hữu cổ phần.'),
    subItemPara(
      '6. Trong thời hạn 05 ngày làm việc kể từ ngày thanh toán hết mọi khoản nợ, người đại diện theo pháp luật nộp hồ sơ giải thể hoàn tất tới cơ quan đăng ký kinh doanh.'
    ),

    articleHeading('Điều 55. Hiệu lực của Điều lệ'),
    bodyPara(
      'Điều lệ này có hiệu lực thi hành kể từ ngày Công ty được cơ quan đăng ký kinh doanh cấp Giấy chứng nhận đăng ký doanh nghiệp.'
    ),

    articleHeading('Điều 56. Thể thức sửa đổi, bổ sung các điều khoản của Điều lệ'),
    bodyPara(
      '1. Các vấn đề liên quan đến tổ chức và hoạt động của Công ty chưa được đề cập trong Điều lệ này sẽ áp dụng theo Luật Doanh nghiệp và pháp luật liên quan.'
    ),
    bodyPara(
      '2. Trường hợp có điều khoản nào trái hoặc dẫn đến việc thi hành trái quy định pháp luật hiện hành thì điều khoản đó không có hiệu lực và được trình sửa đổi tại kỳ họp Đại hội đồng cổ đông gần nhất.'
    ),
    bodyPara(
      '3. Mọi nội dung sửa đổi, bổ sung Điều lệ phải được Đại hội đồng cổ đông họp xem xét và thông qua đúng trình tự pháp luật.'
    ),

    articleHeading('Điều 57. Điều khoản cuối cùng'),
    bodyPara(
      'Bản Điều lệ này đã được tập thể cổ đông sáng lập xem xét kỹ lưỡng từng chương, từng điều và cùng ký tên chấp thuận.'
    ),
    bodyPara(
      'Bản Điều lệ này gồm 06 chương 57 điều, được lập thành {{so_ban_dieu_le}} bản có giá trị pháp lý như nhau: 01 bản đăng ký tại cơ quan đăng ký kinh doanh, 01 bản lưu trữ tại trụ sở chính Công ty, và 01 bản trao cho mỗi cổ đông sáng lập. Mọi bản sao, trích lục chỉ có giá trị khi có xác nhận của các thành viên Hội đồng quản trị.'
    ),

    // Khối ngày ký & chữ ký của tất cả cổ đông sáng lập
    wPara([{ text: '{{noi_ky}}, {{ngay_ky|date}}', italic: true, size: 26 }], {
      align: 'center',
      spaceBefore: 160,
      spaceAfter: 30,
      keepNext: true,
    }),
    wPara([{ text: 'Chữ Ký Của Tất Cả Các Cổ Đông Sáng Lập', italic: true, size: 26 }], {
      align: 'center',
      spaceBefore: 0,
      spaceAfter: 120,
      keepNext: true,
    }),
    wPara([{ text: '{#co_dong}', size: 22 }], { spaceBefore: 0, spaceAfter: 0 }),
    wPara([{ text: '', size: 26 }], { spaceBefore: 240, spaceAfter: 160 }),
    wPara([{ text: '{{ho_ten_hoa}}', size: 26 }], {
      align: 'left',
      leftIndent: 567,
      spaceBefore: 40,
      spaceAfter: 140,
    }),
    wPara([{ text: '{/co_dong}', size: 22 }], { spaceBefore: 0, spaceAfter: 0 })
  );

  return buildPortraitDocxWithPageNumbers(blocks.join(''));
}

export const DIEU_LE_CTCP_TEMPLATE_ID = 'tpl_stc_dieu_le_ctcp';

/**
 * Tạo đối tượng BieuMauWord hoàn chỉnh để nạp 1 chạm vào Kho biểu mẫu Cloud (Sở Tài chính)
 */
export function createDieuLeCtcpTemplate(): BieuMauWord {
  const buffer = buildDieuLeCtcpDocxBuffer();
  const inspected = inspectDocxTemplate(buffer);
  const now = new Date().toISOString();

  return {
    id: DIEU_LE_CTCP_TEMPLATE_ID,
    ten_bieu_mau: 'Điều lệ Công ty cổ phần',
    the_loai: 'SO_TAI_CHINH',
    nhom: 'DIEU_LE',
    hau_to_file: 'DieuLeCongTyCoPhan',
    ap_dung_loai_hinh: ['CO_PHAN'],
    ap_dung_nghiep_vu: ['THANH_LAP_MOI', 'THAY_DOI_NOI_DUNG'],
    can_cu_phap_ly: 'Luật Doanh nghiệp 2020 (sửa đổi Luật 76/2025/QH15) & Nghị định 168/2025/NĐ-CP',
    phien_ban: 'v1.0',
    ngay_ap_dung: now.slice(0, 10),
    trang_thai: 'HIEU_LUC',
    la_mau_mac_dinh: false,
    nguon_luu: 'CLOUD',
    ten_file_goc: 'Dieu_le_Cong_ty_Co_phan.docx',
    kich_thuoc_bytes: buffer.byteLength,
    ngay_tai_len: now,
    truong_phat_hien: inspected.truong_phat_hien,
    vong_lap_phat_hien: inspected.vong_lap_phat_hien,
    file_data: buffer,
  };
}

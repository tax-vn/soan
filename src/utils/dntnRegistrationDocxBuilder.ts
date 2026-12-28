/**
 * Trình tạo file Word mẫu (.docx) chuẩn OOXML khổ A4 dọc (Portrait)
 * cho MẪU SỐ 1 — GIẤY ĐỀ NGHỊ ĐĂNG KÝ DOANH NGHIỆP (DOANH NGHIỆP TƯ NHÂN)
 * (Ban hành kèm Thông tư 68/2025/TT-BTC, Nghị định 168/2025/NĐ-CP — Nhóm Hồ sơ Sở Tài chính).
 *
 * Cấu trúc đầy đủ theo biểu mẫu chuẩn 7 mục:
 *  - Phần đầu: Quốc hiệu, Tiêu ngữ, thông tin Chủ doanh nghiệp tư nhân (địa chỉ 2 cấp + khung kê khai bổ sung).
 *  - Mục 1: Tình trạng thành lập (Thành lập mới / Chuyển đổi HKD / Chuyển đổi CSBT xã hội) & khung thông tin chuyển đổi.
 *  - Mục 2: Tên doanh nghiệp (Tiếng Việt, tiếng nước ngoài, viết tắt).
 *  - Mục 3: Địa chỉ trụ sở chính (đơn vị hành chính 2 cấp) & Khu công nghiệp/KCX/KKT/KCNC.
 *  - Mục 4: Bảng Ngành, nghề kinh doanh 4 cột (lặp tự động {#nganh_nghe}, ghép chi tiết).
 *  - Mục 5: Vốn đầu tư & Bảng Tài sản góp vốn 6 nhóm + Tổng số.
 *  - Mục 6: Bảng Thông tin đăng ký thuế 2 cột (chỉ tiêu 6.1 đến 6.9).
 *  - Mục 7: Phương thức đóng BHXH, cam kết và khối ký tên Chủ doanh nghiệp tư nhân.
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
  size?: number; // half-points (22 = 11pt, 24 = 12pt, 26 = 13pt, 28 = 14pt)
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
}

function wPara(runs: Array<string | RunOpt>, opts?: ParaOpt): string {
  const align = opts?.align ?? 'left';
  const before = opts?.spaceBefore ?? 45;
  const after = opts?.spaceAfter ?? 45;
  const line = opts?.line ?? 260;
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

/** Đoạn văn nhiều cột căn thẳng hàng bằng tab stop (chuẩn cho mọi hàng ô tích chọn trong Word, Xem trước A4 & In PDF) */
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

/** Khung viền 1 ô (dùng cho hộp thông tin dự phòng của cá nhân & hộ kinh doanh chuyển đổi) */
function buildBoxedPanel(paragraphsXml: string[], width = 9468): string {
  const row = `<w:tr><w:trPr><w:cantSplit/></w:trPr>${wCell({
    width,
    vAlign: 'top',
    contentXml: paragraphsXml.join(''),
  })}</w:tr>`;
  return buildTableXml([width], [row], { bordered: true, cellPadLR: 100, cellPadTB: 70 });
}

/** Bảng danh sách tùy chọn kèm ô vuông căn thẳng bên phải (không viền) */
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
        spaceBefore: 25,
        spaceAfter: 25,
        line: 245,
      }),
    })}${wCell({
      width: boxW,
      vAlign: 'center',
      noWrap: true,
      contentXml: wPara([{ text: it.box, size: fontSize }], {
        align: 'center',
        spaceBefore: 25,
        spaceAfter: 25,
        line: 245,
      }),
    })}</w:tr>`;
  });
  return buildTableXml([labelW, boxW], rows, { bordered: false, cellPadLR: 20, cellPadTB: 10 });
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

/** Mục 5: Bảng Tài sản góp vốn (6 loại tài sản + Tổng số, tổng 9468 dxa) */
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
          { text: 'Giá trị vốn của từng tài sản trong vốn đầu tư ', bold: true, size: 23 },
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

/** Mục 6: Bảng Thông tin đăng ký thuế (2 cột, chỉ tiêu 6.1 đến 6.9, tổng 9468 dxa) */
function buildTaxRegistrationTable(): string {
  const sttW = 760;
  const contentW = 9468 - sttW; // 8708
  const innerW = contentW - 150; // 8558 (trừ padding trái/phải của ô cha)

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

  const row61 = taxRow(
    '6.1',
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

  const row62 = taxRow(
    '6.2',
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

  const row63 = taxRow(
    '6.3',
    [
      p24([
        { text: 'Địa chỉ nhận thông báo thuế ' },
        { text: '(chỉ kê khai nếu địa chỉ nhận thông báo thuế khác địa chỉ trụ sở chính)', italic: true },
        { text: ':' },
      ]),
      p24(['Số nhà/phòng, ngách/hẻm, ngõ/kiệt, đường/phố/đại lộ, tổ/xóm/ấp/thôn: {{thue_so_nha}}']),
      p24(['Xã/Phường/Đặc khu: {{thue_xa_phuong}}']),
      p24(['Tỉnh/Thành phố trực thuộc trung ương: {{thue_tinh_thanh}}']),
      p24([
        { text: 'Điện thoại (' },
        { text: 'nếu có', italic: true },
        { text: '): {{thue_dien_thoai}}          Số fax (' },
        { text: 'nếu có', italic: true },
        { text: '): ' },
      ]),
      p24([
        { text: 'Thư điện tử (' },
        { text: 'nếu có', italic: true },
        { text: '): {{thue_email}}' },
      ], 25),
    ].join('')
  );

  const row64 = taxRow(
    '6.4',
    p24(
      [
        { text: 'Ngày bắt đầu hoạt động' },
        { text: '3', superscript: true },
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

  const row65 = taxRow(
    '6.5',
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

  const row66 = taxRow(
    '6.6',
    [
      p24(['Năm tài chính:']),
      p24([
        { text: 'Áp dụng từ ngày {{nam_tai_chinh_tu}} đến ngày {{nam_tai_chinh_den}}' },
        { text: '4', superscript: true },
      ]),
      p24([{ text: '(ghi ngày, tháng bắt đầu và kết thúc niên độ kế toán)', italic: true }], 25),
    ].join('')
  );

  const row67 = taxRow(
    '6.7',
    p24(
      [
        { text: 'Tổng số lao động ' },
        { text: '(dự kiến)', italic: true },
        { text: ': {{tong_so_lao_dong_du_kien}}' },
      ],
      25
    )
  );

  const row68 = taxRow(
    '6.8',
    [
      p24(['Hoạt động theo dự án BOT/BTO/BT/BOO, BLT, BTL, O&M:']),
      wTabRowPara(['Có {{cb_bot_co}}', 'Không {{cb_bot_khong}}'], [3400], {
        size: 24,
        spaceBefore: 20,
        spaceAfter: 25,
      }),
    ].join('')
  );

  const row69 = taxRow(
    '6.9',
    [
      p24([{ text: 'Phương pháp tính thuế GTGT' }, { text: '5', superscript: true }, { text: ':' }], 20),
      wTabCheckboxPara('Khấu trừ', '{{cb_gtgt_khau_tru}}', 5600, 24, 20),
      wTabCheckboxPara('Trực tiếp trên GTGT', '{{cb_gtgt_tt_gtgt}}', 5600, 24, 20),
      wTabCheckboxPara('Trực tiếp trên doanh số', '{{cb_gtgt_tt_doanh_so}}', 5600, 24, 20),
      wTabCheckboxPara('Không phải nộp thuế GTGT', '{{cb_gtgt_khong_nop}}', 5600, 24, 25),
    ].join('')
  );

  return buildTableXml(
    [sttW, contentW],
    [headerRow, row61, row62, row63, row64, row65, row66, row67, row68, row69],
    { bordered: true, cellPadLR: 75, cellPadTB: 45 }
  );
}

/**
 * Tạo ArrayBuffer file .docx chuẩn Mẫu số 1 — Giấy đề nghị đăng ký Doanh nghiệp tư nhân
 */
export function buildMau1DangKyDntnDocxBuffer(): ArrayBuffer {
  const blocks: string[] = [];

  // ==================== TRANG 1: QUỐC HIỆU & THÔNG TIN CHỦ DNTN ====================
  blocks.push(
    wPara([{ text: 'Mẫu số 1', bold: true, size: 26 }], {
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
      spaceAfter: 50,
      line: 220,
    }),
    wPara([{ text: '{{noi_ky}}, {{ngay_ky|date}}', italic: true, size: 26 }], {
      align: 'center',
      spaceBefore: 10,
      spaceAfter: 90,
      line: 250,
    }),
    wPara([{ text: 'GIẤY ĐỀ NGHỊ ĐĂNG KÝ DOANH NGHIỆP', bold: true, size: 28 }], {
      align: 'center',
      spaceBefore: 20,
      spaceAfter: 20,
      line: 260,
    }),
    wPara([{ text: 'DOANH NGHIỆP TƯ NHÂN', bold: true, size: 28 }], {
      align: 'center',
      spaceBefore: 0,
      spaceAfter: 120,
      line: 260,
    }),
    wPara(
      [
        { text: 'Kính gửi: ', size: 26 },
        { text: '{{co_quan_tiep_nhan}}', size: 26 },
      ],
      { align: 'center', spaceBefore: 30, spaceAfter: 80 }
    ),
    wPara(
      [
        { text: 'Tôi là', size: 26 },
        { text: '1', superscript: true, size: 26 },
        { text: ' (', size: 26 },
        { text: 'ghi họ tên bằng chữ in hoa', italic: true, size: 26 },
        { text: '): ', size: 26 },
        { text: '{{dntn_chu_ho_ten_hoa}}', bold: true, size: 26 },
      ],
      { spaceBefore: 35, spaceAfter: 40 }
    ),
    wPara([{ text: 'Ngày, tháng, năm sinh: {{dntn_chu_ngay_sinh}}', size: 26 }], {
      spaceBefore: 30,
      spaceAfter: 40,
    }),
    wPara([{ text: 'Giới tính: {{dntn_chu_gioi_tinh}}', size: 26 }], {
      spaceBefore: 30,
      spaceAfter: 40,
    }),
    wPara([{ text: 'Số định danh cá nhân: {{dntn_chu_so_dinh_danh}}', size: 26 }], {
      spaceBefore: 30,
      spaceAfter: 40,
    }),
    wPara([{ text: 'Địa chỉ liên lạc:', size: 26 }], {
      spaceBefore: 30,
      spaceAfter: 30,
    }),
    wPara(
      [
        {
          text: 'Số nhà/phòng, ngách/hẻm, ngõ/kiệt, đường/phố/đại lộ, tổ/xóm/ấp/thôn: {{dntn_chu_so_nha_ll}}',
          size: 26,
        },
      ],
      { spaceBefore: 25, spaceAfter: 35 }
    ),
    wPara([{ text: 'Xã/Phường/Đặc khu: {{dntn_chu_xa_phuong_ll}}', size: 26 }], {
      spaceBefore: 25,
      spaceAfter: 35,
    }),
    wPara([{ text: 'Tỉnh/Thành phố trực thuộc trung ương: {{dntn_chu_tinh_thanh_ll}}', size: 26 }], {
      spaceBefore: 25,
      spaceAfter: 35,
    }),
    wPara(
      [
        { text: 'Điện thoại (', size: 26 },
        { text: 'nếu có', italic: true, size: 26 },
        { text: '): {{dntn_chu_dien_thoai}}          Thư điện tử (', size: 26 },
        { text: 'nếu có', italic: true, size: 26 },
        { text: '): {{dntn_chu_email}}', size: 26 },
      ],
      { spaceBefore: 25, spaceAfter: 60 }
    ),
    wPara(
      [
        {
          text: 'Trường hợp không có số định danh cá nhân hoặc việc kết nối giữa Cơ sở dữ liệu quốc gia về đăng ký doanh nghiệp với Cơ sở dữ liệu quốc gia về dân cư bị gián đoạn thì đề nghị kê khai các thông tin cá nhân dưới đây:',
          italic: true,
          size: 25,
        },
      ],
      { align: 'both', spaceBefore: 40, spaceAfter: 50 }
    ),
    buildBoxedPanel([
      wPara(
        [
          {
            text: 'Dân tộc: {{dntn_chu_dan_toc}}                    Quốc tịch: {{dntn_chu_quoc_tich}}',
            size: 25,
          },
        ],
        { spaceBefore: 25, spaceAfter: 35 }
      ),
      wPara(
        [
          { text: 'Số Hộ chiếu (', size: 25 },
          { text: 'đối với cá nhân không có số định danh cá nhân', italic: true, size: 25 },
          { text: '): ............................................', size: 25 },
        ],
        { spaceBefore: 25, spaceAfter: 35 }
      ),
      wPara(
        [
          {
            text: 'Ngày cấp: {{dntn_chu_ngay_cap}}          Nơi cấp: {{dntn_chu_noi_cap}}',
            size: 25,
          },
        ],
        { spaceBefore: 25, spaceAfter: 35 }
      ),
      wPara([{ text: 'Nơi thường trú:', size: 25 }], { spaceBefore: 25, spaceAfter: 25 }),
      wPara(
        [
          {
            text: 'Số nhà/phòng, ngách/hẻm, ngõ/kiệt, đường/phố/đại lộ, tổ/xóm/ấp/thôn: {{dntn_chu_so_nha_tt}}',
            size: 25,
          },
        ],
        { spaceBefore: 20, spaceAfter: 30 }
      ),
      wPara([{ text: 'Xã/Phường/Đặc khu: {{dntn_chu_xa_phuong_tt}}', size: 25 }], {
        spaceBefore: 20,
        spaceAfter: 30,
      }),
      wPara(
        [{ text: 'Tỉnh/Thành phố trực thuộc trung ương: {{dntn_chu_tinh_thanh_tt}}', size: 25 }],
        { spaceBefore: 20, spaceAfter: 20 }
      ),
    ]),

    // ==================== MỤC 1: TÌNH TRẠNG THÀNH LẬP ====================
    wPara([{ text: 'Đăng ký doanh nghiệp tư nhân do tôi làm chủ với các nội dung sau:', bold: true, size: 26 }], {
      spaceBefore: 110,
      spaceAfter: 50,
    }),
    wPara(
      [
        { text: '1. Tình trạng thành lập ', bold: true, size: 26 },
        { text: '(đánh dấu X vào ô thích hợp):', italic: true, size: 26 },
      ],
      { spaceBefore: 40, spaceAfter: 35, keepNext: true }
    ),
    buildCheckboxListTable([
      { label: 'Thành lập mới', box: '{{cb_tinh_trang_moi}}' },
      { label: 'Thành lập trên cơ sở chuyển đổi từ hộ kinh doanh', box: '{{cb_chuyen_doi_hkd}}' },
      {
        label: [
          'Thành lập trên cơ sở chuyển đổi từ cơ sở bảo trợ xã hội/quỹ xã hội/quỹ từ thiện',
          { text: '2', superscript: true },
        ],
        box: '{{cb_chuyen_doi_csbt}}',
      },
    ]),

    // Thông tin hộ kinh doanh chuyển đổi (mẫu chuẩn, chỉ kê khai khi chuyển đổi từ HKD)
    wPara(
      [
        { text: '- Thông tin về hộ kinh doanh được chuyển đổi ', bold: true, size: 25 },
        {
          text: '(phải kê khai trong trường hợp thành lập doanh nghiệp trên cơ sở chuyển đổi từ hộ kinh doanh):',
          italic: true,
          size: 25,
        },
      ],
      { align: 'both', spaceBefore: 80, spaceAfter: 35 }
    ),
    wPara(
      [
        { text: 'Tên hộ kinh doanh (', size: 25 },
        { text: 'ghi bằng chữ in hoa', italic: true, size: 25 },
        { text: '): ..................................................................................', size: 25 },
      ],
      { spaceBefore: 25, spaceAfter: 30 }
    ),
    wPara(
      [
        {
          text: 'Mã số hộ kinh doanh/Mã số đăng ký hộ kinh doanh/Mã số thuế: ....................................',
          size: 25,
        },
      ],
      { spaceBefore: 25, spaceAfter: 45 }
    ),
    wPara(
      [
        {
          text: 'Trường hợp không khai thác được thông tin về hộ kinh doanh được chuyển đổi từ Cơ sở dữ liệu về đăng ký hộ kinh doanh hoặc thông tin khai thác được về hộ kinh doanh được chuyển đổi từ Cơ sở dữ liệu về đăng ký hộ kinh doanh không đầy đủ, không chính xác thì kê khai thêm các nội dung sau:',
          italic: true,
          size: 24,
        },
      ],
      { align: 'both', spaceBefore: 25, spaceAfter: 40 }
    ),
    buildBoxedPanel([
      wPara([{ text: 'Địa chỉ trụ sở hộ kinh doanh: ....................................................................................', size: 24 }], {
        spaceBefore: 20,
        spaceAfter: 30,
      }),
      wPara([{ text: 'Tên chủ hộ kinh doanh: ...............................................................................................', size: 24 }], {
        spaceBefore: 20,
        spaceAfter: 30,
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
        { align: 'both', spaceBefore: 20, spaceAfter: 25 }
      ),
      wTabRowPara(['☐ Chứng minh nhân dân', '☐ Căn cước công dân'], [4500], {
        size: 24,
        spaceBefore: 15,
        spaceAfter: 20,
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
        { size: 24, spaceBefore: 15, spaceAfter: 30 }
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
        { align: 'both', spaceBefore: 20, spaceAfter: 30 }
      ),
      wPara(
        [
          { text: 'Ngày cấp: ..../..../........   Nơi cấp: ..............................   Ngày hết hạn (', size: 24 },
          { text: 'nếu có', italic: true, size: 24 },
          { text: '): ..../..../........', size: 24 },
        ],
        { spaceBefore: 20, spaceAfter: 20 }
      ),
    ]),

    // Thông tin cơ sở bảo trợ xã hội / quỹ xã hội / quỹ từ thiện được chuyển đổi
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
      { align: 'both', spaceBefore: 80, spaceAfter: 35 }
    ),
    wPara(
      [
        { text: 'Tên cơ sở bảo trợ xã hội/quỹ xã hội/quỹ từ thiện (', size: 25 },
        { text: 'ghi bằng chữ in hoa', italic: true, size: 25 },
        { text: '): ................................', size: 25 },
      ],
      { spaceBefore: 20, spaceAfter: 30 }
    ),
    wPara(
      [
        {
          text: 'Số Giấy chứng nhận đăng ký thành lập (Đối với cơ sở bảo trợ xã hội)/Số Giấy phép thành lập và công nhận điều lệ quỹ (Đối với quỹ xã hội/quỹ từ thiện): ................ Ngày cấp: ..../..../........ Nơi cấp: ......................',
          size: 25,
        },
      ],
      { align: 'both', spaceBefore: 20, spaceAfter: 30 }
    ),
    wPara(
      [
        { text: 'Mã số thuế của cơ sở bảo trợ xã hội/quỹ xã hội/quỹ từ thiện (', size: 25 },
        { text: 'chỉ kê khai mã số thuế 10 số', italic: true, size: 25 },
        { text: '): ............................', size: 25 },
      ],
      { spaceBefore: 20, spaceAfter: 30 }
    ),
    wPara([{ text: 'Địa chỉ trụ sở chính: ...................................................................................................', size: 25 }], {
      spaceBefore: 20,
      spaceAfter: 30,
    }),
    wPara([{ text: 'Tên người đại diện cơ sở bảo trợ xã hội/quỹ xã hội/quỹ từ thiện: .......................................', size: 25 }], {
      spaceBefore: 20,
      spaceAfter: 30,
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
      { align: 'both', spaceBefore: 20, spaceAfter: 25 }
    ),
    wTabRowPara(['☐ Chứng minh nhân dân', '☐ Căn cước công dân'], [4500], {
      size: 25,
      spaceBefore: 15,
      spaceAfter: 20,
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
      { size: 25, spaceBefore: 15, spaceAfter: 30 }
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
      { align: 'both', spaceBefore: 20, spaceAfter: 25 }
    ),
    wPara(
      [
        { text: 'Ngày cấp: ..../..../........   Nơi cấp: .....................   Ngày hết hạn (', size: 25 },
        { text: 'nếu có', italic: true, size: 25 },
        { text: '): ..../..../....', size: 25 },
      ],
      { spaceBefore: 15, spaceAfter: 45 }
    ),
    wPara(
      [
        {
          text: '- Doanh nghiệp thực hiện dự án đầu tư được đăng ký đầu tư theo thủ tục đầu tư đặc biệt   ☐',
          bold: true,
          size: 25,
        },
      ],
      { spaceBefore: 35, spaceAfter: 35 }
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
      { align: 'both', spaceBefore: 25, spaceAfter: 70 }
    ),

    // ==================== MỤC 2: TÊN DOANH NGHIỆP ====================
    wPara([{ text: '2. Tên doanh nghiệp:', bold: true, size: 26 }], {
      spaceBefore: 70,
      spaceAfter: 40,
      keepNext: true,
    }),
    wPara(
      [
        { text: 'Tên doanh nghiệp viết bằng tiếng Việt (', size: 26 },
        { text: 'ghi bằng chữ in hoa', italic: true, size: 26 },
        { text: '): ', size: 26 },
        { text: '{{ten_cong_ty_hoa}}', bold: true, size: 26 },
      ],
      { spaceBefore: 25, spaceAfter: 35 }
    ),
    wPara(
      [
        { text: 'Tên doanh nghiệp viết bằng tiếng nước ngoài (', size: 26 },
        { text: 'nếu có', italic: true, size: 26 },
        { text: '): {{ten_nuoc_ngoai}}', size: 26 },
      ],
      { spaceBefore: 25, spaceAfter: 35 }
    ),
    wPara(
      [
        { text: 'Tên doanh nghiệp viết tắt (', size: 26 },
        { text: 'nếu có', italic: true, size: 26 },
        { text: '): {{ten_viet_tat}}', size: 26 },
      ],
      { spaceBefore: 25, spaceAfter: 55 }
    ),

    // ==================== MỤC 3: ĐỊA CHỈ TRỤ SỞ CHÍNH ====================
    wPara([{ text: '3. Địa chỉ trụ sở chính:', bold: true, size: 26 }], {
      spaceBefore: 60,
      spaceAfter: 40,
      keepNext: true,
    }),
    wPara(
      [
        {
          text: 'Số nhà/phòng, ngách/hẻm, ngõ/kiệt, đường/phố/đại lộ, tổ/xóm/ấp/thôn: {{so_nha_duong}}',
          size: 26,
        },
      ],
      { spaceBefore: 25, spaceAfter: 35 }
    ),
    wPara([{ text: 'Xã/Phường/Đặc khu: {{xa_phuong}}', size: 26 }], {
      spaceBefore: 25,
      spaceAfter: 35,
    }),
    wPara([{ text: 'Tỉnh/Thành phố trực thuộc trung ương: {{tinh_thanh_pho}}', size: 26 }], {
      spaceBefore: 25,
      spaceAfter: 35,
    }),
    wPara(
      [
        { text: 'Điện thoại: {{dien_thoai}}          Số fax (', size: 26 },
        { text: 'nếu có', italic: true, size: 26 },
        { text: '): {{fax}}', size: 26 },
      ],
      { spaceBefore: 25, spaceAfter: 35 }
    ),
    wPara(
      [
        { text: 'Thư điện tử (', size: 26 },
        { text: 'nếu có', italic: true, size: 26 },
        { text: '): {{email}}          Website (', size: 26 },
        { text: 'nếu có', italic: true, size: 26 },
        { text: '): {{website}}', size: 26 },
      ],
      { spaceBefore: 25, spaceAfter: 45 }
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
      { align: 'both', spaceBefore: 30, spaceAfter: 30 }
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
      { spaceBefore: 90, spaceAfter: 45, keepNext: true }
    ),
    buildBusinessLinesTable(),

    // ==================== MỤC 5: VỐN ĐẦU TƯ ====================
    wPara([{ text: '5. Vốn đầu tư:', bold: true, size: 26 }], {
      spaceBefore: 100,
      spaceAfter: 40,
      keepNext: true,
    }),
    wPara(
      [
        { text: 'Vốn đầu tư (', size: 26 },
        { text: 'bằng số; VNĐ', italic: true, size: 26 },
        { text: '): ', size: 26 },
        { text: '{{von_dieu_le|number}}', bold: true, size: 26 },
      ],
      { spaceBefore: 25, spaceAfter: 35 }
    ),
    wPara(
      [
        { text: 'Vốn đầu tư (', size: 26 },
        { text: 'bằng chữ; VNĐ', italic: true, size: 26 },
        { text: '): {{von_dieu_le_chu}}', size: 26 },
      ],
      { spaceBefore: 25, spaceAfter: 35 }
    ),
    wPara(
      [
        { text: 'Giá trị tương đương theo đơn vị tiền nước ngoài (', size: 26 },
        { text: 'nếu có, bằng số, loại ngoại tệ', italic: true, size: 26 },
        { text: '): .........................', size: 26 },
      ],
      { spaceBefore: 25, spaceAfter: 35 }
    ),
    wPara(
      [
        {
          text: 'Có hiển thị thông tin về giá trị tương đương theo đơn vị tiền tệ nước ngoài trên Giấy chứng nhận đăng ký doanh nghiệp hay không?   Có {{cb_hien_thi_ngoai_te_co}}     Không {{cb_hien_thi_ngoai_te_khong}}',
          size: 26,
        },
      ],
      { align: 'both', spaceBefore: 25, spaceAfter: 50 }
    ),
    wPara([{ text: 'Tài sản góp vốn:', size: 26 }], {
      spaceBefore: 30,
      spaceAfter: 35,
      keepNext: true,
    }),
    buildCapitalAssetsTable(),

    // ==================== MỤC 6: THÔNG TIN ĐĂNG KÝ THUẾ ====================
    wPara([{ text: '6. Thông tin đăng ký thuế:', bold: true, size: 26 }], {
      spaceBefore: 110,
      spaceAfter: 45,
      keepNext: true,
    }),
    buildTaxRegistrationTable(),

    // ==================== MỤC 7: THÔNG TIN ĐÓNG BHXH & CAM KẾT ====================
    wPara(
      [
        { text: '7. Thông tin về việc đóng bảo hiểm xã hội', bold: true, size: 26 },
        { text: '6', bold: true, superscript: true, size: 26 },
        { text: ':', bold: true, size: 26 },
      ],
      {
        spaceBefore: 100,
        spaceAfter: 40,
        keepNext: true,
      }
    ),
    wPara(
      [
        { text: 'Phương thức đóng bảo hiểm xã hội (', size: 26 },
        { text: 'chọn 1 trong 3 phương thức', italic: true, size: 26 },
        { text: '):', size: 26 },
      ],
      { spaceBefore: 25, spaceAfter: 35 }
    ),
    wTabRowPara(
      ['{{cb_bhxh_thang}} Hàng tháng', '{{cb_bhxh_3thang}} 3 tháng một lần', '{{cb_bhxh_6thang}} 06 tháng một lần'],
      [3150, 6300],
      { size: 26, spaceBefore: 20, spaceAfter: 55 }
    ),
    wPara([{ text: 'Lưu ý:', bold: true, italic: true, size: 25 }], {
      spaceBefore: 20,
      spaceAfter: 25,
    }),
    wPara(
      [
        {
          text: '- Doanh nghiệp đăng ký ngành, nghề kinh doanh chính là nông nghiệp, lâm nghiệp, ngư nghiệp, diêm nghiệp và trả lương theo sản phẩm, theo khoán: có thể lựa chọn 1 trong 3 phương thức đóng bảo hiểm xã hội: hàng tháng, 03 tháng một lần, 06 tháng một lần.',
          size: 25,
        },
      ],
      { align: 'both', spaceBefore: 20, spaceAfter: 30 }
    ),
    wPara(
      [
        {
          text: '- Doanh nghiệp đăng ký ngành, nghề kinh doanh chính khác: đánh dấu vào phương thức đóng bảo hiểm xã hội hàng tháng.',
          size: 25,
        },
      ],
      { align: 'both', spaceBefore: 20, spaceAfter: 60 }
    ),
    wPara(
      [
        {
          text: 'Trường hợp hồ sơ đăng ký doanh nghiệp hợp lệ, đề nghị Quý Cơ quan đăng công bố nội dung đăng ký doanh nghiệp trên Cổng thông tin quốc gia về đăng ký doanh nghiệp.',
          size: 26,
        },
      ],
      { align: 'both', spaceBefore: 40, spaceAfter: 45 }
    ),
    wPara([{ text: 'Tôi cam kết:', size: 26 }], { spaceBefore: 30, spaceAfter: 30 }),
    wPara(
      [
        {
          text: '- Bản thân không thuộc diện cấm thành lập và quản lý doanh nghiệp theo quy định tại Luật Doanh nghiệp, không đồng thời là chủ doanh nghiệp tư nhân khác, không là chủ hộ kinh doanh, không là thành viên công ty hợp danh;',
          size: 26,
        },
      ],
      { align: 'both', spaceBefore: 20, spaceAfter: 30 }
    ),
    wPara(
      [
        {
          text: '- Trụ sở doanh nghiệp thuộc quyền sử dụng hợp pháp của tôi và được sử dụng đúng mục đích theo quy định của pháp luật;',
          size: 26,
        },
      ],
      { align: 'both', spaceBefore: 20, spaceAfter: 30 }
    ),
    wPara(
      [
        {
          text: '- Chịu trách nhiệm trước pháp luật về tính hợp pháp, chính xác và trung thực của nội dung đăng ký doanh nghiệp trên.',
          size: 26,
        },
      ],
      { align: 'both', spaceBefore: 20, spaceAfter: 110 }
    ),

    // Khối ký tên căn phải (bảng 2 cột không viền)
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
            wPara([{ text: 'CHỦ DOANH NGHIỆP TƯ NHÂN', bold: true, size: 26 }], {
              align: 'center',
              spaceBefore: 20,
              spaceAfter: 20,
              line: 250,
            }),
            wPara(
              [
                { text: '(Ký và ghi họ tên)', italic: true, size: 25 },
                { text: '7', superscript: true, size: 25 },
              ],
              {
                align: 'center',
                spaceBefore: 0,
                spaceAfter: 1600,
                line: 250,
              }
            ),
            wPara([{ text: '{{dntn_chu_ho_ten_hoa}}', bold: true, size: 26 }], {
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

    // ==================== CHÚ THÍCH NGUYÊN VĂN (1–7) ====================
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
      { align: 'both', spaceBefore: 20, spaceAfter: 25, line: 230 }
    ),
    wPara(
      [
        { text: '2', superscript: true, size: 22 },
        {
          text: ' Trường hợp đăng ký thành lập doanh nghiệp tư nhân trên cơ sở chuyển đổi từ cơ sở bảo trợ xã hội/quỹ xã hội/quỹ từ thiện qua mạng thông tin điện tử thì người nộp hồ sơ scan Giấy chứng nhận đăng ký thành lập (đối với cơ sở bảo trợ xã hội)/Giấy phép thành lập và công nhận điều lệ quỹ (đối với quỹ xã hội/quỹ từ thiện) trong hồ sơ đăng ký doanh nghiệp qua mạng thông tin điện tử và nộp bản chính Giấy này tới Cơ quan đăng ký kinh doanh cấp tỉnh để được cấp Giấy chứng nhận đăng ký doanh nghiệp theo quy định tại khoản 7 Điều 28 Nghị định số 168/2025/NĐ-CP ngày 30/6/2025 của Chính phủ về đăng ký doanh nghiệp.',
          size: 22,
        },
      ],
      { align: 'both', spaceBefore: 20, spaceAfter: 25, line: 230 }
    ),
    wPara(
      [
        { text: '3', superscript: true, size: 22 },
        {
          text: ' Trường hợp doanh nghiệp được cấp Giấy chứng nhận đăng ký doanh nghiệp sau ngày bắt đầu hoạt động đã kê khai thì ngày bắt đầu hoạt động là ngày doanh nghiệp được cấp Giấy chứng nhận đăng ký doanh nghiệp.',
          size: 22,
        },
      ],
      { align: 'both', spaceBefore: 20, spaceAfter: 25, line: 230 }
    ),
    wPara(
      [
        { text: '4', superscript: true, size: 22 },
        {
          text: ' - Trường hợp niên độ kế toán theo năm dương lịch thì ghi từ ngày 01/01 đến ngày 31/12.',
          size: 22,
        },
      ],
      { align: 'both', spaceBefore: 20, spaceAfter: 15, line: 230 }
    ),
    wPara(
      [
        {
          text: '- Trường hợp niên độ kế toán theo năm tài chính khác năm dương lịch thì ghi ngày, tháng bắt đầu niên độ kế toán là ngày đầu tiên của quý; ngày, tháng kết thúc niên độ kế toán là ngày cuối cùng của quý.',
          size: 22,
        },
      ],
      { align: 'both', spaceBefore: 10, spaceAfter: 15, line: 230 }
    ),
    wPara(
      [
        {
          text: '- Tổng thời gian từ ngày bắt đầu đến ngày kết thúc niên độ kế toán phải đủ 12 tháng hoặc 4 quý liên tiếp.',
          size: 22,
        },
      ],
      { align: 'both', spaceBefore: 10, spaceAfter: 25, line: 230 }
    ),
    wPara(
      [
        { text: '5', superscript: true, size: 22 },
        { text: ' Chỉ kê khai trong trường hợp thành lập mới. Doanh nghiệp căn cứ vào quy định của pháp luật về thuế giá trị gia tăng và dự kiến hoạt động kinh doanh của doanh nghiệp để xác định 01 trong 04 phương pháp tính thuế giá trị gia tăng tại chỉ tiêu này, trừ trường hợp doanh nghiệp mua bán, chế tác vàng, bạc, đá quý có thể chọn thêm phương pháp trực tiếp trên GTGT ngoài các phương pháp khác (', size: 22 },
        { text: 'nếu có', italic: true, size: 22 },
        { text: ').', size: 22 },
      ],
      { align: 'both', spaceBefore: 20, spaceAfter: 25, line: 230 }
    ),
    wPara(
      [
        { text: '6', superscript: true, size: 22 },
        {
          text: ' Không kê khai trong trường hợp thành lập doanh nghiệp trên cơ sở chuyển đổi loại hình doanh nghiệp.',
          size: 22,
        },
      ],
      { align: 'both', spaceBefore: 20, spaceAfter: 25, line: 230 }
    ),
    wPara(
      [
        { text: '7', superscript: true, size: 22 },
        { text: ' - Chủ doanh nghiệp tư nhân ký trực tiếp vào phần này.', size: 22 },
      ],
      { align: 'both', spaceBefore: 20, spaceAfter: 15, line: 230 }
    ),
    wPara(
      [
        {
          text: '- Trường hợp Tòa án hoặc Trọng tài chỉ định người thực hiện thủ tục đăng ký doanh nghiệp thì người được chỉ định ký trực tiếp vào phần này.',
          size: 22,
        },
      ],
      { align: 'both', spaceBefore: 10, spaceAfter: 40, line: 230 }
    )
  );

  return buildPortraitDocxWithPageNumbers(blocks.join(''));
}

export const MAU_1_DNTN_TEMPLATE_ID = 'tpl_stc_mau1_dntn';

/**
 * Tạo đối tượng BieuMauWord hoàn chỉnh để nạp 1 chạm vào Kho biểu mẫu Cloud (Sở Tài chính)
 */
export function createMau1DangKyDntnTemplate(): BieuMauWord {
  const buffer = buildMau1DangKyDntnDocxBuffer();
  const inspected = inspectDocxTemplate(buffer);
  const now = new Date().toISOString();

  return {
    id: MAU_1_DNTN_TEMPLATE_ID,
    ten_bieu_mau: 'Mẫu số 1 - Giấy đề nghị đăng ký doanh nghiệp tư nhân',
    the_loai: 'SO_TAI_CHINH',
    nhom: 'GIAY_DE_NGHI',
    hau_to_file: 'MauSo1_DangKyDNTN',
    ap_dung_loai_hinh: ['DNTN'],
    ap_dung_nghiep_vu: ['THANH_LAP_MOI'],
    can_cu_phap_ly: 'Thông tư 68/2025/TT-BTC & Nghị định 168/2025/NĐ-CP',
    phien_ban: 'v1.0',
    ngay_ap_dung: now.slice(0, 10),
    trang_thai: 'HIEU_LUC',
    la_mau_mac_dinh: false,
    nguon_luu: 'CLOUD',
    ten_file_goc: 'Mau_so_1_Dang_ky_doanh_nghiep_tu_nhan.docx',
    kich_thuoc_bytes: buffer.byteLength,
    ngay_tai_len: now,
    truong_phat_hien: inspected.truong_phat_hien,
    vong_lap_phat_hien: inspected.vong_lap_phat_hien,
    file_data: buffer,
  };
}

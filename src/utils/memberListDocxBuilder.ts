/**
 * Trình tạo file Word mẫu (.docx) chuẩn OOXML khổ A4 ngang (Landscape)
 * cho Mẫu số 6 — DANH SÁCH THÀNH VIÊN CÔNG TY TRÁCH NHIỆM HỮU HẠN HAI THÀNH VIÊN TRỞ LÊN
 * (Thuộc nhóm Hồ sơ Sở Tài chính — Thông tư 68/2025/TT-BTC).
 *
 * Cấu trúc chuẩn 14 cột gộp ô (Vốn góp triệu đồng gồm 3 cột con 9-10-11), dòng đánh số 1..14,
 * tự động tách mục I (Thành viên là cá nhân) và mục II (Thành viên là tổ chức, chỉ hiển thị khi có),
 * dòng đủ chiều cao để thành viên ký trực tiếp tại Cột 13, kèm khung ký tên Người đại diện theo pháp luật.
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
  size?: number; // half-points (20 = 10pt, 21 = 10.5pt, 22 = 11pt, 24 = 12pt)
}

function wRun(opt: RunOpt): string {
  const sz = opt.size ?? 20;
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

function wPara(
  runs: Array<string | RunOpt>,
  opts?: {
    align?: 'left' | 'center' | 'right' | 'both';
    spaceBefore?: number;
    spaceAfter?: number;
    line?: number;
  }
): string {
  const align = opts?.align ?? 'center';
  const before = opts?.spaceBefore ?? 20;
  const after = opts?.spaceAfter ?? 20;
  const line = opts?.line ?? 240;
  const pPr = `<w:pPr><w:spacing w:before="${before}" w:after="${after}" w:line="${line}" w:lineRule="auto"/><w:jc w:val="${align}"/></w:pPr>`;
  const inner = runs
    .map((r) => (typeof r === 'string' ? wRun({ text: r }) : wRun(r)))
    .join('');
  return `<w:p>${pPr}${inner}</w:p>`;
}

interface CellSpec {
  width: number;
  gridSpan?: number;
  vMerge?: 'restart' | 'continue';
  vAlign?: 'top' | 'center' | 'bottom';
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
    `<w:vAlign w:val="${spec.vAlign ?? 'center'}"/>`,
  ];
  const inner = spec.contentXml ?? '<w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr></w:p>';
  return `<w:tc><w:tcPr>${tcPrParts.join('')}</w:tcPr>${inner}</w:tc>`;
}

function buildLandscapeDocx(bodyInnerXml: string): ArrayBuffer {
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
        <w:sz w:val="22"/>
        <w:szCs w:val="22"/>
      </w:rPr>
    </w:rPrDefault>
  </w:docDefaults>
</w:styles>`
  );

  // Khổ A4 ngang: 297mm x 210mm (16838 x 11906 dxa), lề trái/phải 620 dxa (~1.09cm), trên/dưới 720 dxa (~1.27cm)
  const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    ${bodyInnerXml}
    <w:sectPr>
      <w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/>
      <w:pgMar w:top="720" w:right="620" w:bottom="720" w:left="620" w:header="400" w:footer="400" w:gutter="0"/>
    </w:sectPr>
  </w:body>
</w:document>`;

  zip.file('word/document.xml', documentXml);

  return zip.generate({
    type: 'arraybuffer',
    mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  }) as ArrayBuffer;
}

function buildBorderedTableXml(
  colWidths: number[],
  rowsXml: string[]
): string {
  const totalWidth = colWidths.reduce((sum, w) => sum + w, 0);
  const tblGrid = `<w:tblGrid>${colWidths.map((w) => `<w:gridCol w:w="${w}"/>`).join('')}</w:tblGrid>`;
  return `<w:tbl>
    <w:tblPr>
      <w:tblW w:w="${totalWidth}" w:type="dxa"/>
      <w:jc w:val="center"/>
      <w:tblLayout w:type="fixed"/>
      <w:tblBorders>
        <w:top w:val="single" w:sz="6" w:space="0" w:color="000000"/>
        <w:left w:val="single" w:sz="6" w:space="0" w:color="000000"/>
        <w:bottom w:val="single" w:sz="6" w:space="0" w:color="000000"/>
        <w:right w:val="single" w:sz="6" w:space="0" w:color="000000"/>
        <w:insideH w:val="single" w:sz="4" w:space="0" w:color="000000"/>
        <w:insideV w:val="single" w:sz="4" w:space="0" w:color="000000"/>
      </w:tblBorders>
      <w:tblCellMar>
        <w:top w:w="60" w:type="dxa"/>
        <w:left w:w="55" w:type="dxa"/>
        <w:bottom w:w="60" w:type="dxa"/>
        <w:right w:w="55" w:type="dxa"/>
      </w:tblCellMar>
    </w:tblPr>
    ${tblGrid}
    ${rowsXml.join('')}
  </w:tbl>`;
}

/**
 * Tạo nội dung nhị phân .docx chuẩn Mẫu số 6 — Danh sách thành viên công ty TNHH 2TV trở lên
 * (Tổng chiều rộng 14 cột = 15598 dxa, vừa khít trang A4 ngang).
 */
export function buildMau6DanhSachThanhVienDocxBuffer(): ArrayBuffer {
  const colWidths = [
    440,  // 1: STT
    1280, // 2: Tên thành viên
    1020, // 3: Ngày tháng năm sinh đối với thành viên là cá nhân
    580,  // 4: Giới tính
    1920, // 5: Loại giấy tờ, số, ngày cấp, cơ quan cấp Giấy tờ pháp lý của cá nhân
    680,  // 6: Quốc tịch
    580,  // 7: Dân tộc
    2020, // 8: Địa chỉ liên lạc
    1820, // 9: Phần vốn góp (triệu đồng)
    660,  // 10: Tỷ lệ (%)
    1280, // 11: Loại tài sản, số lượng giá trị tài sản góp vốn
    1060, // 12: Thời hạn góp vốn
    1658, // 13: Chữ ký của thành viên
    600,  // 14: Ghi chú
  ];
  const totalWidth = colWidths.reduce((sum, w) => sum + w, 0); // 15598

  const hCell = (
    runs: Array<string | RunOpt>,
    width: number,
    extra?: Partial<CellSpec>
  ) =>
    wCell({
      width,
      contentXml: wPara(runs, {
        align: 'center',
        spaceBefore: 30,
        spaceAfter: 30,
        line: 225,
      }),
      ...extra,
    });

  // Bảng I: Thành viên là cá nhân (14 cột giống hệt mẫu chuẩn)
  const indHeaderRow1 = `<w:tr><w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>${[
    hCell([{ text: 'STT', size: 20 }], colWidths[0], { vMerge: 'restart' }),
    hCell([{ text: 'Tên thành viên', size: 20 }], colWidths[1], { vMerge: 'restart' }),
    hCell(
      [{ text: 'Ngày tháng năm sinh đối với thành viên là cá nhân', size: 20 }],
      colWidths[2],
      { vMerge: 'restart' }
    ),
    hCell([{ text: 'Giới tính', size: 20 }], colWidths[3], { vMerge: 'restart' }),
    hCell(
      [{ text: 'Loại giấy tờ, số, ngày cấp, cơ quan cấp Giấy tờ pháp lý của cá nhân', size: 20 }],
      colWidths[4],
      { vMerge: 'restart' }
    ),
    hCell([{ text: 'Quốc tịch', size: 20 }], colWidths[5], { vMerge: 'restart' }),
    hCell([{ text: 'Dân tộc', size: 20 }], colWidths[6], { vMerge: 'restart' }),
    hCell([{ text: 'Địa chỉ liên lạc', size: 20 }], colWidths[7], { vMerge: 'restart' }),
    hCell(
      [{ text: 'Vốn góp (triệu đồng)', size: 20 }],
      colWidths[8] + colWidths[9] + colWidths[10],
      { gridSpan: 3 }
    ),
    hCell([{ text: 'Thời hạn góp vốn', size: 20 }], colWidths[11], { vMerge: 'restart' }),
    hCell([{ text: 'Chữ ký của thành viên', size: 20 }], colWidths[12], { vMerge: 'restart' }),
    hCell([{ text: 'Ghi chú', size: 20 }], colWidths[13], { vMerge: 'restart' }),
  ].join('')}</w:tr>`;

  const indHeaderRow2 = `<w:tr><w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>${[
    wCell({ width: colWidths[0], vMerge: 'continue' }),
    wCell({ width: colWidths[1], vMerge: 'continue' }),
    wCell({ width: colWidths[2], vMerge: 'continue' }),
    wCell({ width: colWidths[3], vMerge: 'continue' }),
    wCell({ width: colWidths[4], vMerge: 'continue' }),
    wCell({ width: colWidths[5], vMerge: 'continue' }),
    wCell({ width: colWidths[6], vMerge: 'continue' }),
    wCell({ width: colWidths[7], vMerge: 'continue' }),
    hCell(
      [
        { text: 'Phần vốn góp ', size: 19 },
        {
          text: '(bằng số; VNĐ và giá trị tương đương theo đơn vị tiền nước ngoài: bằng số, loại ngoại tệ, nếu có)',
          italic: true,
          size: 19,
        },
      ],
      colWidths[8]
    ),
    hCell([{ text: 'Tỷ lệ (%)', italic: true, size: 19 }], colWidths[9]),
    hCell([{ text: 'Loại tài sản, số lượng giá trị tài sản góp vốn', size: 19 }], colWidths[10]),
    wCell({ width: colWidths[11], vMerge: 'continue' }),
    wCell({ width: colWidths[12], vMerge: 'continue' }),
    wCell({ width: colWidths[13], vMerge: 'continue' }),
  ].join('')}</w:tr>`;

  const indNumberRow = `<w:tr><w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>${colWidths
    .map((w, idx) =>
      wCell({
        width: w,
        contentXml: wPara([{ text: String(idx + 1), size: 19 }], {
          align: 'center',
          spaceBefore: 20,
          spaceAfter: 20,
          line: 220,
        }),
      })
    )
    .join('')}</w:tr>`;

  const indDataTags = [
    '{#thanh_vien_ca_nhan}{{stt}}',
    '{{ho_ten_hoa}}',
    '{{ngay_sinh}}',
    '{{gioi_tinh}}',
    '{{giay_to_phap_ly_nhieu_dong}}',
    '{{quoc_tich}}',
    '{{dan_toc}}',
    '{{dia_chi_lien_lac}}',
    '{{so_von_gop_trieu}}',
    '{{ty_le_gop_von_so}}',
    '{{loai_tai_san_gop}}',
    '{{thoi_han_gop_ngan}}',
    '',
    '{{ghi_chu}}{/thanh_vien_ca_nhan}',
  ];

  // Chiều cao tối thiểu 820 dxa (~1.45cm) để đủ khoảng trống ký tay ở Cột 13
  const indDataRow = `<w:tr><w:trPr><w:trHeight w:val="820" w:hRule="atLeast"/><w:cantSplit/></w:trPr>${indDataTags
    .map((tag, idx) =>
      wCell({
        width: colWidths[idx],
        vAlign: 'center',
        contentXml: wPara([{ text: tag, size: 20 }], {
          align: 'center',
          spaceBefore: 40,
          spaceAfter: 40,
          line: 235,
        }),
      })
    )
    .join('')}</w:tr>`;

  const individualTableXml = buildBorderedTableXml(colWidths, [
    indHeaderRow1,
    indHeaderRow2,
    indNumberRow,
    indDataRow,
  ]);

  // Bảng II (Tùy chọn — chỉ hiển thị khi công ty có thành viên là tổ chức)
  const orgColWidths = [
    440,  // 1: STT
    1850, // 2: Tên tổ chức
    1750, // 3: Mã số DN / Giấy tờ pháp lý của tổ chức
    2200, // 4: Địa chỉ trụ sở chính
    1900, // 5: Người đại diện theo ủy quyền (Họ tên, số giấy tờ)
    1650, // 6: Phần vốn góp (triệu đồng)
    660,  // 7: Tỷ lệ (%)
    1300, // 8: Loại tài sản góp vốn
    1150, // 9: Thời hạn góp vốn
    1998, // 10: Chữ ký của người đại diện theo pháp luật của tổ chức
    700,  // 11: Ghi chú
  ]; // sum = 15598

  const orgHeaderRow1 = `<w:tr><w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>${[
    hCell([{ text: 'STT', size: 20 }], orgColWidths[0], { vMerge: 'restart' }),
    hCell([{ text: 'Tên thành viên là tổ chức', size: 20 }], orgColWidths[1], { vMerge: 'restart' }),
    hCell(
      [{ text: 'Mã số doanh nghiệp / Giấy tờ pháp lý của tổ chức', size: 20 }],
      orgColWidths[2],
      { vMerge: 'restart' }
    ),
    hCell([{ text: 'Địa chỉ trụ sở chính', size: 20 }], orgColWidths[3], { vMerge: 'restart' }),
    hCell([{ text: 'Người đại diện theo ủy quyền', size: 20 }], orgColWidths[4], { vMerge: 'restart' }),
    hCell(
      [{ text: 'Vốn góp (triệu đồng)', size: 20 }],
      orgColWidths[5] + orgColWidths[6] + orgColWidths[7],
      { gridSpan: 3 }
    ),
    hCell([{ text: 'Thời hạn góp vốn', size: 20 }], orgColWidths[8], { vMerge: 'restart' }),
    hCell([{ text: 'Chữ ký của thành viên', size: 20 }], orgColWidths[9], { vMerge: 'restart' }),
    hCell([{ text: 'Ghi chú', size: 20 }], orgColWidths[10], { vMerge: 'restart' }),
  ].join('')}</w:tr>`;

  const orgHeaderRow2 = `<w:tr><w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>${[
    wCell({ width: orgColWidths[0], vMerge: 'continue' }),
    wCell({ width: orgColWidths[1], vMerge: 'continue' }),
    wCell({ width: orgColWidths[2], vMerge: 'continue' }),
    wCell({ width: orgColWidths[3], vMerge: 'continue' }),
    wCell({ width: orgColWidths[4], vMerge: 'continue' }),
    hCell([{ text: 'Phần vốn góp', size: 19 }], orgColWidths[5]),
    hCell([{ text: 'Tỷ lệ (%)', italic: true, size: 19 }], orgColWidths[6]),
    hCell([{ text: 'Loại tài sản góp vốn', size: 19 }], orgColWidths[7]),
    wCell({ width: orgColWidths[8], vMerge: 'continue' }),
    wCell({ width: orgColWidths[9], vMerge: 'continue' }),
    wCell({ width: orgColWidths[10], vMerge: 'continue' }),
  ].join('')}</w:tr>`;

  const orgNumberRow = `<w:tr><w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>${orgColWidths
    .map((w, idx) =>
      wCell({
        width: w,
        contentXml: wPara([{ text: String(idx + 1), size: 19 }], {
          align: 'center',
          spaceBefore: 20,
          spaceAfter: 20,
          line: 220,
        }),
      })
    )
    .join('')}</w:tr>`;

  const orgDataTags = [
    '{#thanh_vien_to_chuc}{{stt}}',
    '{{ho_ten_hoa}}',
    '{{giay_to_phap_ly_nhieu_dong}}',
    '{{dia_chi_lien_lac}}',
    '{{nguoi_dai_dien_uy_quyen}} ({{so_dinh_danh_ndd_uq}})',
    '{{so_von_gop_trieu}}',
    '{{ty_le_gop_von_so}}',
    '{{loai_tai_san_gop}}',
    '{{thoi_han_gop_ngan}}',
    '',
    '{{ghi_chu}}{/thanh_vien_to_chuc}',
  ];

  const orgDataRow = `<w:tr><w:trPr><w:trHeight w:val="820" w:hRule="atLeast"/><w:cantSplit/></w:trPr>${orgDataTags
    .map((tag, idx) =>
      wCell({
        width: orgColWidths[idx],
        vAlign: 'center',
        contentXml: wPara([{ text: tag, size: 20 }], {
          align: 'center',
          spaceBefore: 40,
          spaceAfter: 40,
          line: 235,
        }),
      })
    )
    .join('')}</w:tr>`;

  const orgSectionXml = [
    wPara([{ text: '{#co_tv_to_chuc}II. Thành viên là tổ chức', size: 21 }], {
      align: 'left',
      spaceBefore: 140,
      spaceAfter: 50,
      line: 240,
    }),
    buildBorderedTableXml(orgColWidths, [
      orgHeaderRow1,
      orgHeaderRow2,
      orgNumberRow,
      orgDataRow,
    ]),
    wPara([{ text: '{/co_tv_to_chuc}', size: 4 }], {
      align: 'left',
      spaceBefore: 0,
      spaceAfter: 0,
      line: 120,
    }),
  ].join('');

  // Khối ký tên góc phải phía dưới (đúng bố cục mẫu gốc)
  const leftSigW = 9200;
  const rightSigW = totalWidth - leftSigW; // 6398
  const rightSigContent = [
    wPara([{ text: '{{noi_ky}}, {{ngay_ky|date}}', italic: true, size: 21 }], {
      align: 'center',
      spaceBefore: 160,
      spaceAfter: 40,
      line: 240,
    }),
    wPara([{ text: 'NGƯỜI ĐẠI DIỆN THEO PHÁP LUẬT', bold: true, size: 21 }], {
      align: 'center',
      spaceBefore: 0,
      spaceAfter: 30,
      line: 240,
    }),
    wPara([{ text: '(Ký và ghi họ tên)', italic: true, size: 21 }], {
      align: 'center',
      spaceBefore: 0,
      spaceAfter: 1600,
      line: 240,
    }),
    wPara([{ text: '{{ndd_ho_ten_hoa}}', size: 22 }], {
      align: 'center',
      spaceBefore: 0,
      spaceAfter: 40,
      line: 240,
    }),
  ].join('');

  const signatureTableXml = `<w:tbl>
    <w:tblPr>
      <w:tblW w:w="${totalWidth}" w:type="dxa"/>
      <w:jc w:val="center"/>
      <w:tblLayout w:type="fixed"/>
      <w:tblBorders>
        <w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>
        <w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>
        <w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>
        <w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>
        <w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>
        <w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>
      </w:tblBorders>
    </w:tblPr>
    <w:tblGrid>
      <w:gridCol w:w="${leftSigW}"/>
      <w:gridCol w:w="${rightSigW}"/>
    </w:tblGrid>
    <w:tr>
      <w:trPr><w:cantSplit/></w:trPr>
      ${wCell({ width: leftSigW, vAlign: 'top' })}
      ${wCell({ width: rightSigW, vAlign: 'top', contentXml: rightSigContent })}
    </w:tr>
  </w:tbl>`;

  const titleXml = wPara(
    [
      {
        text: 'DANH SÁCH THÀNH VIÊN CÔNG TY TRÁCH NHIỆM HỮU HẠN HAI THÀNH VIÊN TRỞ LÊN',
        bold: true,
        size: 24,
      },
    ],
    {
      align: 'center',
      spaceBefore: 0,
      spaceAfter: 100,
      line: 260,
    }
  );

  const section1HeadingXml = wPara(
    [{ text: 'I. Thành viên là cá nhân', size: 21 }],
    {
      align: 'left',
      spaceBefore: 20,
      spaceAfter: 50,
      line: 240,
    }
  );

  return buildLandscapeDocx(
    `${titleXml}${section1HeadingXml}${individualTableXml}${orgSectionXml}${signatureTableXml}`
  );
}

export const MAU_6_TV_TNHH2TV_TEMPLATE_ID = 'tpl_stc_06_danh_sach_thanh_vien_tnhh_2tv';

/**
 * Đóng gói đầy đủ bản ghi BieuMauWord cho Mẫu số 6 để lưu lên kho Cloud (Hồ sơ Sở Tài chính)
 */
export function createMau6DanhSachThanhVienTemplate(): BieuMauWord {
  const buffer = buildMau6DanhSachThanhVienDocxBuffer();
  const inspected = inspectDocxTemplate(buffer);
  return {
    id: MAU_6_TV_TNHH2TV_TEMPLATE_ID,
    ten_bieu_mau: 'Mẫu số 6 - Danh sách thành viên công ty trách nhiệm hữu hạn hai thành viên trở lên',
    the_loai: 'SO_TAI_CHINH',
    nhom: 'DANH_SACH_TV_CD',
    hau_to_file: 'DanhSachThanhVienTNHH2TV',
    ap_dung_loai_hinh: ['TNHH_2TV'],
    ap_dung_nghiep_vu: ['THANH_LAP_MOI', 'THAY_DOI_NOI_DUNG'],
    can_cu_phap_ly: 'Thông tư 68/2025/TT-BTC (Mẫu số 6 · Khổ A4 ngang 14 cột)',
    phien_ban: 'v1.0',
    ngay_ap_dung: new Date().toISOString().slice(0, 10),
    trang_thai: 'HIEU_LUC',
    la_mau_mac_dinh: false,
    nguon_luu: 'CLOUD',
    ten_file_goc: 'Mau_so_6_Danh_sach_thanh_vien_TNHH_2TV.docx',
    kich_thuoc_bytes: buffer.byteLength,
    ngay_tai_len: new Date().toISOString(),
    truong_phat_hien: inspected.truong_phat_hien,
    vong_lap_phat_hien: inspected.vong_lap_phat_hien,
    file_data: buffer,
  };
}

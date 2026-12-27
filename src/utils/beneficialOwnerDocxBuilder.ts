/**
 * Trình tạo file Word mẫu (.docx) chuẩn OOXML khổ A4 ngang (Landscape)
 * cho Mẫu 68 — DANH SÁCH CHỦ SỞ HỮU HƯỞNG LỢI CỦA DOANH NGHIỆP
 * (Ban hành kèm Thông tư 68/2025/TT-BTC — thuộc nhóm Hồ sơ Sở Tài chính).
 *
 * Cấu trúc bảng 18 cột gộp ô (vMerge + gridSpan), dòng đánh số 1..18 (14=12+13),
 * vòng lặp động {#chu_so_huu_huong_loi}...{/chu_so_huu_huong_loi} và khung ký tên chuẩn.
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
  size?: number; // half-points (19 = 9.5pt, 20 = 10pt, 22 = 11pt, 24 = 12pt)
}

function wRun(opt: RunOpt): string {
  const sz = opt.size ?? 19;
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

/**
 * Tạo nội dung nhị phân .docx chuẩn Mẫu 68 — Danh sách chủ sở hữu hưởng lợi của doanh nghiệp
 * (Tổng chiều rộng 18 cột = 15598 dxa, vừa khít trang A4 ngang).
 */
export function buildDanhSachCshHuongLoiDocxBuffer(): ArrayBuffer {
  const colWidths = [
    440,  // 1: STT
    1150, // 2: Họ và tên
    840,  // 3: Ngày, tháng, năm sinh
    560,  // 4: Giới tính
    1850, // 5: Số, ngày cấp, cơ quan cấp Giấy tờ pháp lý của cá nhân
    660,  // 6: Quốc tịch
    580,  // 7: Dân tộc
    1820, // 8: Địa chỉ liên lạc
    650,  // 9: Tỷ lệ sở hữu VĐL - Trực tiếp
    630,  // 10: Tỷ lệ sở hữu VĐL - Gián tiếp
    620,  // 11: Tỷ lệ sở hữu VĐL - Tổng
    650,  // 12: Tỷ lệ sở hữu CPBQ - Trực tiếp
    630,  // 13: Tỷ lệ sở hữu CPBQ - Gián tiếp
    748,  // 14: Tỷ lệ sở hữu CPBQ - Tổng (14=12+13)
    880,  // 15: Thành viên hợp danh
    1020, // 16: Nhóm cá nhân có quan hệ gia đình/hợp đồng
    960,  // 17: Kiểm soát doanh nghiệp
    910,  // 18: Người quản lý doanh nghiệp
  ];
  const totalWidth = colWidths.reduce((sum, w) => sum + w, 0); // 15598

  const tblGrid = `<w:tblGrid>${colWidths.map((w) => `<w:gridCol w:w="${w}"/>`).join('')}</w:tblGrid>`;

  const hCell = (text: string, width: number, extra?: Partial<CellSpec>) =>
    wCell({
      width,
      contentXml: wPara([{ text, size: 19 }], { align: 'center', spaceBefore: 30, spaceAfter: 30, line: 220 }),
      ...extra,
    });

  // Dòng tiêu đề 1 (các cột đơn gộp dọc vMerge="restart", nhóm 9-11 và 12-14 gộp ngang gridSpan=3)
  const headerRow1 = `<w:tr><w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>${[
    hCell('STT', colWidths[0], { vMerge: 'restart' }),
    hCell('Họ và tên', colWidths[1], { vMerge: 'restart' }),
    hCell('Ngày, tháng, năm sinh', colWidths[2], { vMerge: 'restart' }),
    hCell('Giới tính', colWidths[3], { vMerge: 'restart' }),
    hCell('Số, ngày cấp, cơ quan cấp Giấy tờ pháp lý của cá nhân', colWidths[4], { vMerge: 'restart' }),
    hCell('Quốc tịch', colWidths[5], { vMerge: 'restart' }),
    hCell('Dân tộc', colWidths[6], { vMerge: 'restart' }),
    hCell('Địa chỉ liên lạc', colWidths[7], { vMerge: 'restart' }),
    hCell('Tỷ lệ sở hữu vốn điều lệ', colWidths[8] + colWidths[9] + colWidths[10], { gridSpan: 3 }),
    hCell('Tỷ lệ sở hữu cổ phần có quyền biểu quyết', colWidths[11] + colWidths[12] + colWidths[13], { gridSpan: 3 }),
    hCell('Thành viên hợp danh', colWidths[14], { vMerge: 'restart' }),
    hCell('Nhóm cá nhân có quan hệ gia đình/hợp đồng', colWidths[15], { vMerge: 'restart' }),
    hCell('Kiểm soát doanh nghiệp', colWidths[16], { vMerge: 'restart' }),
    hCell('Người quản lý doanh nghiệp', colWidths[17], { vMerge: 'restart' }),
  ].join('')}</w:tr>`;

  // Dòng tiêu đề 2 (phần tiếp nối vMerge="continue" và 6 cột con Trực tiếp / Gián tiếp / Tổng)
  const headerRow2 = `<w:tr><w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>${[
    wCell({ width: colWidths[0], vMerge: 'continue' }),
    wCell({ width: colWidths[1], vMerge: 'continue' }),
    wCell({ width: colWidths[2], vMerge: 'continue' }),
    wCell({ width: colWidths[3], vMerge: 'continue' }),
    wCell({ width: colWidths[4], vMerge: 'continue' }),
    wCell({ width: colWidths[5], vMerge: 'continue' }),
    wCell({ width: colWidths[6], vMerge: 'continue' }),
    wCell({ width: colWidths[7], vMerge: 'continue' }),
    hCell('Trực tiếp', colWidths[8]),
    hCell('Gián tiếp', colWidths[9]),
    hCell('Tổng', colWidths[10]),
    hCell('Trực tiếp', colWidths[11]),
    hCell('Gián tiếp', colWidths[12]),
    hCell('Tổng', colWidths[13]),
    wCell({ width: colWidths[14], vMerge: 'continue' }),
    wCell({ width: colWidths[15], vMerge: 'continue' }),
    wCell({ width: colWidths[16], vMerge: 'continue' }),
    wCell({ width: colWidths[17], vMerge: 'continue' }),
  ].join('')}</w:tr>`;

  // Dòng đánh số cột 1..18 (14=12+13), in đậm căn giữa
  const colLabels = [
    '1',
    '2',
    '3',
    '4',
    '5',
    '6',
    '7',
    '8',
    '9',
    '10',
    '11',
    '12',
    '13',
    '14=12+13',
    '15',
    '16',
    '17',
    '18',
  ];
  const numberRow = `<w:tr><w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>${colLabels
    .map((lbl, idx) =>
      wCell({
        width: colWidths[idx],
        contentXml: wPara([{ text: lbl, bold: true, size: 18 }], {
          align: 'center',
          spaceBefore: 20,
          spaceAfter: 20,
          line: 220,
        }),
      })
    )
    .join('')}</w:tr>`;

  // Dòng dữ liệu lặp động cho từng Chủ sở hữu hưởng lợi
  const dataTags = [
    '{#chu_so_huu_huong_loi}{{stt}}',
    '{{ho_ten_hoa}}',
    '{{ngay_sinh}}',
    '{{gioi_tinh}}',
    '{{giay_to_phap_ly_nhieu_dong}}',
    '{{quoc_tich}}',
    '{{dan_toc}}',
    '{{dia_chi_lien_lac}}',
    '{{ty_le_vdl_tt}}',
    '{{ty_le_vdl_gt}}',
    '{{ty_le_vdl_tong}}',
    '{{ty_le_cpbq_tt}}',
    '{{ty_le_cpbq_gt}}',
    '{{ty_le_cpbq_tong}}',
    '{{danh_dau_tvhd}}',
    '{{nhom_quan_he}}',
    '{{kiem_soat_dn}}',
    '{{nguoi_quan_ly_dn}}{/chu_so_huu_huong_loi}',
  ];

  const dataRow = `<w:tr><w:trPr><w:cantSplit/></w:trPr>${dataTags
    .map((tag, idx) =>
      wCell({
        width: colWidths[idx],
        vAlign: 'center',
        contentXml: wPara([{ text: tag, size: 19 }], {
          align: 'center',
          spaceBefore: 40,
          spaceAfter: 40,
          line: 230,
        }),
      })
    )
    .join('')}</w:tr>`;

  const mainTableXml = `<w:tbl>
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
        <w:top w:w="55" w:type="dxa"/>
        <w:left w:w="50" w:type="dxa"/>
        <w:bottom w:w="55" w:type="dxa"/>
        <w:right w:w="50" w:type="dxa"/>
      </w:tblCellMar>
    </w:tblPr>
    ${tblGrid}
    ${headerRow1}
    ${headerRow2}
    ${numberRow}
    ${dataRow}
  </w:tbl>`;

  // Khối ký tên góc phải phía dưới (bảng 2 cột không viền)
  const leftSigW = 7200;
  const rightSigW = totalWidth - leftSigW; // 8398
  const rightSigContent = [
    wPara([{ text: '{{noi_ky}}, {{ngay_ky|date}}', italic: true, size: 22 }], {
      align: 'center',
      spaceBefore: 160,
      spaceAfter: 60,
      line: 240,
    }),
    wPara([{ text: 'NGƯỜI ĐẠI DIỆN THEO PHÁP LUẬT/', bold: true, size: 22 }], {
      align: 'center',
      spaceBefore: 20,
      spaceAfter: 10,
      line: 240,
    }),
    wPara([{ text: 'CHỦ TỊCH HỘI ĐỒNG THÀNH VIÊN/', bold: true, size: 22 }], {
      align: 'center',
      spaceBefore: 0,
      spaceAfter: 10,
      line: 240,
    }),
    wPara([{ text: 'CHỦ TỊCH HỘI ĐỒNG QUẢN TRỊ CỦA CÔNG TY', bold: true, size: 22 }], {
      align: 'center',
      spaceBefore: 0,
      spaceAfter: 20,
      line: 240,
    }),
    wPara([{ text: '(Ký và ghi họ tên)', italic: true, size: 22 }], {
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
    [{ text: 'DANH SÁCH CHỦ SỞ HỮU HƯỞNG LỢI CỦA DOANH NGHIỆP', bold: true, size: 24 }],
    {
      align: 'center',
      spaceBefore: 0,
      spaceAfter: 140,
      line: 260,
    }
  );

  const spacerXml = wPara([{ text: '', size: 12 }], {
    align: 'left',
    spaceBefore: 60,
    spaceAfter: 60,
    line: 200,
  });

  return buildLandscapeDocx(`${titleXml}${mainTableXml}${spacerXml}${signatureTableXml}`);
}

export const MAU_68_CSH_TEMPLATE_ID = 'tpl_stc_68_danh_sach_csh_huong_loi';

/**
 * Đóng gói đầy đủ bản ghi BieuMauWord cho Mẫu 68 để lưu lên kho Cloud (Sở Tài chính)
 */
export function createDanhSachCshHuongLoiTemplate(): BieuMauWord {
  const buffer = buildDanhSachCshHuongLoiDocxBuffer();
  const inspected = inspectDocxTemplate(buffer);
  return {
    id: MAU_68_CSH_TEMPLATE_ID,
    ten_bieu_mau: 'Mẫu số 10 - Danh sách chủ sở hữu hưởng lợi của doanh nghiệp',
    the_loai: 'SO_TAI_CHINH',
    nhom: 'CHU_SO_HUU_HUONG_LOI',
    hau_to_file: 'DanhSachCSHHuongLoi',
    ap_dung_loai_hinh: ['TNHH_1TV', 'TNHH_2TV', 'CO_PHAN', 'HOP_DANH'],
    ap_dung_nghiep_vu: ['THANH_LAP_MOI', 'THAY_DOI_NOI_DUNG'],
    can_cu_phap_ly: 'Thông tư 68/2025/TT-BTC (Mẫu số 10 · Khổ A4 ngang 18 cột)',
    phien_ban: 'v1.0',
    ngay_ap_dung: new Date().toISOString().slice(0, 10),
    trang_thai: 'HIEU_LUC',
    la_mau_mac_dinh: false,
    nguon_luu: 'CLOUD',
    ten_file_goc: 'Mau_so_10_Danh_sach_CSH_huong_loi.docx',
    kich_thuoc_bytes: buffer.byteLength,
    ngay_tai_len: new Date().toISOString(),
    truong_phat_hien: inspected.truong_phat_hien,
    vong_lap_phat_hien: inspected.vong_lap_phat_hien,
    file_data: buffer,
  };
}

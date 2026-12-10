import React, { useMemo, useState } from 'react';
import { Check, Copy, Search } from 'lucide-react';
import { DANH_SACH_TRUONG_CHUAN } from '../data/catalogs';

export const FieldGuide: React.FC = () => {
  const [query, setQuery] = useState('');
  const [selectedGroup, setSelectedGroup] = useState<string>('ALL');
  const [copiedTag, setCopiedTag] = useState<string | null>(null);

  const groups = useMemo(() => {
    const set = new Set<string>();
    DANH_SACH_TRUONG_CHUAN.forEach((f) => set.add(f.nhom));
    return Array.from(set);
  }, []);

  const filtered = useMemo(() => {
    const q = query.trim().toLowerCase();
    return DANH_SACH_TRUONG_CHUAN.filter((f) => {
      const matchGroup = selectedGroup === 'ALL' || f.nhom === selectedGroup;
      const matchQuery =
        !q ||
        f.tag.toLowerCase().includes(q) ||
        f.mo_ta.toLowerCase().includes(q) ||
        f.vi_du.toLowerCase().includes(q);
      return matchGroup && matchQuery;
    });
  }, [query, selectedGroup]);

  const handleCopy = async (tag: string) => {
    try {
      await navigator.clipboard.writeText(tag);
      setCopiedTag(tag);
      setTimeout(() => setCopiedTag((cur) => (cur === tag ? null : cur)), 1500);
    } catch {
      // Bỏ qua nếu trình duyệt chặn clipboard
    }
  };

  return (
    <div className="space-y-6">
      <div>
        <h2 className="text-xl font-semibold text-slate-900">
          Hướng dẫn gắn thẻ {`{{truong}}`} vào file Word mẫu & Danh mục trường chuẩn
        </h2>
        <p className="mt-1 text-sm text-slate-500">
          Dùng thống nhất các tên trường dưới đây cho Giấy đề nghị, Điều lệ, Danh sách thành viên, Chủ sở hữu hưởng lợi và Giấy ủy quyền để chỉ cần nhập thông tin doanh nghiệp MỘT LẦN.
        </p>
      </div>

      {/* 3 nguyên tắc gắn thẻ trong Microsoft Word */}
      <div className="grid grid-cols-1 gap-4 md:grid-cols-3">
        <div className="rounded-lg border border-slate-200 bg-white p-5 space-y-2">
          <h3 className="text-sm font-semibold text-slate-900">
            01. Gắn trường đơn & Bộ lọc định dạng
          </h3>
          <p className="text-sm text-slate-600 leading-relaxed">
            Mở file Word gốc của Sở Tài chính, giữ nguyên Quốc hiệu, bảng, cỡ chữ và chỉ thay phần điền thông tin bằng thẻ <code className="font-mono text-xs text-[#1E3A5F]">{`{{ten_cong_ty}}`}</code>. Thêm <code className="font-mono text-xs text-[#1E3A5F]">|upper</code> để tự viết IN HOA, <code className="font-mono text-xs text-[#1E3A5F]">|number</code> để phân cách hàng nghìn, <code className="font-mono text-xs text-[#1E3A5F]">|date</code> để ra "ngày ... tháng ... năm ...".
          </p>
        </div>

        <div className="rounded-lg border border-slate-200 bg-white p-5 space-y-2">
          <h3 className="text-sm font-semibold text-slate-900">
            02. Gắn vòng lặp bảng (Ngành nghề, Thành viên)
          </h3>
          <p className="text-sm text-slate-600 leading-relaxed">
            Trong bảng Word, chỉ cần giữ lại <strong>01 dòng dữ liệu mẫu</strong>. Đặt thẻ mở <code className="font-mono text-xs text-[#1E3A5F]">{`{#nganh_nghe}`}</code> ở đầu ô đầu tiên của dòng và thẻ đóng <code className="font-mono text-xs text-[#1E3A5F]">{`{/nganh_nghe}`}</code> ở cuối ô cuối cùng của cùng dòng đó. Hệ thống tự nhân dòng và giữ nguyên viền bảng.
          </p>
        </div>

        <div className="rounded-lg border border-slate-200 bg-white p-5 space-y-2">
          <h3 className="text-sm font-semibold text-slate-900">
            03. Khắc phục lỗi Word tách run & Điều kiện loại hình
          </h3>
          <p className="text-sm text-slate-600 leading-relaxed">
            Bộ xử lý XML tự động gom các thẻ bị Word chia nhỏ thành nhiều run khi bạn bôi đậm hoặc bật soát chính tả. Để ẩn/hiện đoạn riêng cho từng loại hình trong Điều lệ, bọc đoạn văn bằng <code className="font-mono text-xs text-[#1E3A5F]">{`{#la_cong_ty_co_phan}...{/la_cong_ty_co_phan}`}</code>.
          </p>
        </div>
      </div>

      {/* Ví dụ mẫu gắn thẻ cho Giấy đề nghị & Điều lệ */}
      <div className="rounded-lg border border-slate-200 bg-white p-6 space-y-4">
        <h3 className="text-base font-semibold text-slate-900">
          Ví dụ mẫu cách đặt thẻ trong Giấy đề nghị ĐKDN & Điều lệ công ty
        </h3>
        <div className="grid grid-cols-1 gap-6 lg:grid-cols-2">
          <div className="space-y-2">
            <div className="text-xs font-semibold text-slate-700">
              Mẫu dòng bảng Ngành, nghề kinh doanh (trong Giấy đề nghị)
            </div>
            <div className="overflow-x-auto rounded-md border border-slate-200">
              <table className="w-full text-left text-xs font-mono">
                <thead className="bg-slate-50 border-b border-slate-200 font-sans text-slate-600">
                  <tr>
                    <th className="px-2.5 py-2">STT</th>
                    <th className="px-2.5 py-2">Tên ngành</th>
                    <th className="px-2.5 py-2">Mã ngành</th>
                    <th className="px-2.5 py-2">Chính</th>
                  </tr>
                </thead>
                <tbody>
                  <tr className="text-[#1E3A5F]">
                    <td className="px-2.5 py-2">{`{#nganh_nghe}{{stt}}`}</td>
                    <td className="px-2.5 py-2">{`{{ten_nganh}} {{chi_tiet}}`}</td>
                    <td className="px-2.5 py-2">{`{{ma_nganh}}`}</td>
                    <td className="px-2.5 py-2">{`{{dau_nganh_chinh}}{/nganh_nghe}`}</td>
                  </tr>
                </tbody>
              </table>
            </div>
          </div>

          <div className="space-y-2">
            <div className="text-xs font-semibold text-slate-700">
              Mẫu điều khoản có điều kiện theo loại hình (trong Điều lệ)
            </div>
            <pre className="overflow-x-auto rounded-md border border-slate-200 bg-slate-50 p-3 font-mono text-xs text-slate-800 leading-relaxed whitespace-pre-wrap">
{`Điều 4. Vốn điều lệ: {{von_dieu_le|number}} đồng ({{von_dieu_le_chu}}).
{#la_cong_ty_co_phan}
Tổng số cổ phần: {{tong_so_co_phan|number}} cổ phần, mệnh giá {{menh_gia_co_phan|number}} đồng/CP.
{/la_cong_ty_co_phan}
{#la_tnhh_1tv}
Chủ sở hữu duy nhất: {{chu_so_huu_ho_ten|upper}} (CCCD/MSDN: {{chu_so_huu_so_dinh_danh}}).
{/la_tnhh_1tv}`}
            </pre>
          </div>
        </div>
      </div>

      {/* Bộ lọc & bảng tra cứu nhanh toàn bộ tên trường thống nhất */}
      <div className="space-y-4">
        <div className="flex flex-wrap items-center justify-between gap-3">
          <div className="relative min-w-[260px] flex-1 max-w-md">
            <Search className="pointer-events-none absolute left-3 top-2.5 h-4 w-4 text-slate-400" />
            <input
              type="text"
              className="w-full rounded-md border border-slate-300 bg-white pl-9 pr-3 py-2 text-sm text-slate-900 placeholder:text-slate-400 focus:border-[#1E3A5F] focus:outline-none"
              placeholder="Tìm tên trường (VD: von_dieu_le, ngay_ky, thanh_vien)..."
              value={query}
              onChange={(e) => setQuery(e.target.value)}
            />
          </div>
          <select
            className="rounded-md border border-slate-300 bg-white px-3 py-2 text-sm text-slate-700 focus:border-[#1E3A5F] focus:outline-none"
            value={selectedGroup}
            onChange={(e) => setSelectedGroup(e.target.value)}
          >
            <option value="ALL">Tất cả nhóm trường ({DANH_SACH_TRUONG_CHUAN.length})</option>
            {groups.map((g) => (
              <option key={g} value={g}>
                {g}
              </option>
            ))}
          </select>
        </div>

        <div className="overflow-x-auto rounded-lg border border-slate-200 bg-white">
          <table className="w-full text-left text-sm">
            <thead className="border-b border-slate-200 bg-slate-50 text-xs font-semibold text-slate-600">
              <tr>
                <th className="px-4 py-3">Nhóm</th>
                <th className="px-4 py-3">Thẻ gắn vào Word</th>
                <th className="px-4 py-3">Ý nghĩa</th>
                <th className="px-4 py-3">Kết quả ví dụ</th>
                <th className="px-4 py-3 w-24 text-right">Sao chép</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-200">
              {filtered.map((item) => (
                <tr key={item.tag} className="hover:bg-slate-50/50 align-top">
                  <td className="px-4 py-2.5 text-xs text-slate-500 whitespace-nowrap">
                    {item.nhom}
                  </td>
                  <td className="px-4 py-2.5 font-mono text-xs font-medium text-[#1E3A5F]">
                    {item.tag}
                  </td>
                  <td className="px-4 py-2.5 text-sm text-slate-800">{item.mo_ta}</td>
                  <td className="px-4 py-2.5 text-xs text-slate-500">{item.vi_du}</td>
                  <td className="px-4 py-2.5 text-right">
                    <button
                      type="button"
                      onClick={() => handleCopy(item.tag)}
                      className="inline-flex items-center gap-1 rounded border border-slate-200 bg-white px-2 py-1 text-xs text-slate-600 hover:bg-slate-50 hover:text-slate-900 whitespace-nowrap cursor-pointer"
                    >
                      {copiedTag === item.tag ? (
                        <>
                          <Check className="h-3.5 w-3.5 text-emerald-700" />
                          <span>Đã chép</span>
                        </>
                      ) : (
                        <>
                          <Copy className="h-3.5 w-3.5" />
                          <span>Chép</span>
                        </>
                      )}
                    </button>
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </div>
    </div>
  );
};

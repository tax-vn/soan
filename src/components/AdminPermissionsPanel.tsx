import React, { useCallback, useEffect, useMemo, useState } from 'react';
import {
  CheckCircle2,
  Edit3,
  Lock,
  Plus,
  RefreshCw,
  Shield,
  Trash2,
  Unlock,
  UserPlus,
  Users,
} from 'lucide-react';
import {
  deleteSubAccountPermission,
  fetchAllSubAccounts,
  saveSubAccountPermission,
} from '../firebase/adminService';
import {
  SUPER_ADMIN_EMAIL,
  type BieuMauWord,
  type SubAccountPermission,
  type TheLoaiHoSo,
} from '../types/dossier';
import {
  DANH_SACH_THE_LOAI,
  getTheLoaiCuaBieuMau,
  MO_TA_THE_LOAI_HO_SO,
  TEN_THE_LOAI_HO_SO,
} from '../utils/vietnamese';

interface AdminPermissionsPanelProps {
  adminUid: string;
  cloudTemplates: BieuMauWord[];
}

const inputCls =
  'w-full rounded-md border border-slate-300 bg-white px-3 py-2 text-sm text-slate-900 placeholder:text-slate-400 focus:border-[#1E3A5F] focus:outline-none focus:ring-2 focus:ring-[#1E3A5F]/15';

export const AdminPermissionsPanel: React.FC<AdminPermissionsPanelProps> = ({
  adminUid,
  cloudTemplates,
}) => {
  const [accounts, setAccounts] = useState<SubAccountPermission[]>([]);
  const [loading, setLoading] = useState(true);
  const [saving, setSaving] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [notice, setNotice] = useState<string | null>(null);

  // Form state (create or edit)
  const [showForm, setShowForm] = useState(false);
  const [editingId, setEditingId] = useState<string | null>(null);
  const [email, setEmail] = useState('');
  const [displayName, setDisplayName] = useState('');
  const [role, setRole] = useState<'SUB_USER' | 'MANAGER'>('SUB_USER');
  const [status, setStatus] = useState<'ACTIVE' | 'SUSPENDED'>('ACTIVE');
  const [allowedCategories, setAllowedCategories] = useState<TheLoaiHoSo[]>([
    'SO_TAI_CHINH',
    'BAO_HIEM_XA_HOI',
    'CO_QUAN_THUE',
  ]);
  const [allowAllInCategories, setAllowAllInCategories] = useState(true);
  const [allowedTemplateIds, setAllowedTemplateIds] = useState<string[]>([]);
  const [notes, setNotes] = useState('');

  // Inline delete confirmation
  const [confirmDeleteId, setConfirmDeleteId] = useState<string | null>(null);

  const activeCloudTemplates = useMemo(
    () => cloudTemplates.filter((t) => t.trang_thai === 'HIEU_LUC'),
    [cloudTemplates]
  );

  const templatesByCategory = useMemo(() => {
    const grouped: Record<TheLoaiHoSo, BieuMauWord[]> = {
      SO_TAI_CHINH: [],
      BAO_HIEM_XA_HOI: [],
      CO_QUAN_THUE: [],
    };
    for (const tpl of activeCloudTemplates) {
      const cat = getTheLoaiCuaBieuMau(tpl);
      grouped[cat].push(tpl);
    }
    return grouped;
  }, [activeCloudTemplates]);

  const loadAccounts = useCallback(async () => {
    setLoading(true);
    setError(null);
    try {
      const list = await fetchAllSubAccounts();
      setAccounts(list);
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      setError(
        msg.includes('Quota exceeded')
          ? 'Đã vượt hạn mức Firestore miễn phí trong ngày.'
          : 'Không thể tải danh sách tài khoản con từ Cloud. Vui lòng thử lại.'
      );
    } finally {
      setLoading(false);
    }
  }, []);

  useEffect(() => {
    void loadAccounts();
  }, [loadAccounts]);

  const resetForm = () => {
    setEditingId(null);
    setEmail('');
    setDisplayName('');
    setRole('SUB_USER');
    setStatus('ACTIVE');
    setAllowedCategories(['SO_TAI_CHINH', 'BAO_HIEM_XA_HOI', 'CO_QUAN_THUE']);
    setAllowAllInCategories(true);
    setAllowedTemplateIds([]);
    setNotes('');
  };

  const openCreateForm = () => {
    resetForm();
    setShowForm(true);
    setError(null);
    setNotice(null);
  };

  const openEditForm = (acc: SubAccountPermission) => {
    setEditingId(acc.id);
    setEmail(acc.email);
    setDisplayName(acc.displayName);
    setRole(acc.role);
    setStatus(acc.status);
    setAllowedCategories([...acc.allowedCategories]);
    setAllowAllInCategories(acc.allowAllInCategories);
    setAllowedTemplateIds([...acc.allowedTemplateIds]);
    setNotes(acc.notes);
    setShowForm(true);
    setError(null);
    setNotice(null);
  };

  const toggleCategory = (cat: TheLoaiHoSo) => {
    setAllowedCategories((prev) =>
      prev.includes(cat) ? prev.filter((item) => item !== cat) : [...prev, cat]
    );
  };

  const toggleTemplateId = (id: string) => {
    setAllowedTemplateIds((prev) =>
      prev.includes(id) ? prev.filter((item) => item !== id) : [...prev, id]
    );
  };

  const handleSelectAllInCategory = (cat: TheLoaiHoSo) => {
    const ids = templatesByCategory[cat].map((t) => t.id);
    setAllowedTemplateIds((prev) => Array.from(new Set([...prev, ...ids])));
  };

  const handleClearCategoryTemplates = (cat: TheLoaiHoSo) => {
    const ids = new Set(templatesByCategory[cat].map((t) => t.id));
    setAllowedTemplateIds((prev) => prev.filter((id) => !ids.has(id)));
  };

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    setError(null);
    setNotice(null);

    if (!email.trim() || !email.includes('@')) {
      setError('Vui lòng nhập đúng địa chỉ Gmail / Google của tài khoản con.');
      return;
    }
    if (allowedCategories.length === 0) {
      setError('Vui lòng chọn ít nhất 01 thể loại hồ sơ được phép sử dụng.');
      return;
    }

    setSaving(true);
    try {
      const saved = await saveSubAccountPermission(adminUid, {
        email: email.trim().toLowerCase(),
        displayName,
        role,
        status,
        allowedCategories,
        allowAllInCategories,
        allowedTemplateIds: allowAllInCategories ? [] : allowedTemplateIds,
        notes,
      });

      setAccounts((prev) => {
        const exists = prev.some((a) => a.id === saved.id);
        const next = exists
          ? prev.map((a) => (a.id === saved.id ? saved : a))
          : [...prev, saved];
        return next.sort((a, b) => a.email.localeCompare(b.email));
      });
      setShowForm(false);
      resetForm();
      setNotice(
        editingId
          ? `Đã cập nhật phân quyền cho tài khoản ${saved.email}.`
          : `Đã cấp quyền sử dụng kho mẫu Cloud cho tài khoản ${saved.email}.`
      );
    } catch (err) {
      setError(
        err instanceof Error
          ? err.message
          : 'Không thể lưu phân quyền tài khoản con. Vui lòng thử lại.'
      );
    } finally {
      setSaving(false);
    }
  };

  const handleToggleStatus = async (acc: SubAccountPermission) => {
    setError(null);
    setNotice(null);
    const nextStatus = acc.status === 'ACTIVE' ? 'SUSPENDED' : 'ACTIVE';
    try {
      const updated = await saveSubAccountPermission(adminUid, {
        email: acc.email,
        displayName: acc.displayName,
        role: acc.role,
        status: nextStatus,
        allowedCategories: acc.allowedCategories,
        allowAllInCategories: acc.allowAllInCategories,
        allowedTemplateIds: acc.allowedTemplateIds,
        notes: acc.notes,
      });
      setAccounts((prev) => prev.map((a) => (a.id === updated.id ? updated : a)));
      setNotice(
        nextStatus === 'ACTIVE'
          ? `Đã mở khóa quyền truy cập cho ${acc.email}.`
          : `Đã tạm khóa quyền truy cập kho mẫu của ${acc.email}.`
      );
    } catch (err) {
      setError(
        err instanceof Error ? err.message : 'Không thể thay đổi trạng thái tài khoản.'
      );
    }
  };

  const handleDelete = async (acc: SubAccountPermission) => {
    setError(null);
    setNotice(null);
    try {
      await deleteSubAccountPermission(acc.id);
      setAccounts((prev) => prev.filter((a) => a.id !== acc.id));
      setConfirmDeleteId(null);
      setNotice(`Đã thu hồi toàn bộ quyền và xóa tài khoản con ${acc.email}.`);
    } catch (err) {
      setError(
        err instanceof Error ? err.message : 'Không thể xóa tài khoản con lúc này.'
      );
    }
  };

  return (
    <div className="space-y-6">
      <div className="flex flex-wrap items-start justify-between gap-4">
        <div>
          <div className="flex items-center gap-2 text-xs font-semibold text-[#1E3A5F]">
            <Shield className="h-4 w-4" />
            <span>QUẢN TRỊ TỐI CAO · {SUPER_ADMIN_EMAIL}</span>
          </div>
          <h2 className="mt-1 text-xl font-semibold text-slate-900">
            Phân quyền tài khoản con sử dụng kho biểu mẫu Cloud
          </h2>
          <p className="mt-1 text-sm text-slate-500">
            Chỉ tài khoản quản trị tối cao được phép nạp, sửa, xóa biểu mẫu trên Cloud và cấp quyền truy cập cho từng tài khoản Google con theo thể loại hoặc từng mẫu biểu cụ thể.
          </p>
        </div>

        <div className="flex items-center gap-2 shrink-0">
          <button
            type="button"
            onClick={() => void loadAccounts()}
            disabled={loading}
            className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3.5 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-50 whitespace-nowrap cursor-pointer"
          >
            <RefreshCw className={`h-3.5 w-3.5 ${loading ? 'animate-spin' : ''}`} />
            Làm mới
          </button>
          <button
            type="button"
            onClick={openCreateForm}
            className="inline-flex items-center gap-1.5 rounded-md bg-[#1E3A5F] px-4 py-2 text-xs font-medium text-white hover:bg-[#162C49] whitespace-nowrap cursor-pointer"
          >
            <UserPlus className="h-3.5 w-3.5" />
            Thêm tài khoản con
          </button>
        </div>
      </div>

      {/* Tổng quan nhanh */}
      <div className="grid grid-cols-1 gap-4 sm:grid-cols-4">
        <div className="rounded-lg border border-slate-200 bg-white p-4">
          <div className="text-xs font-medium text-slate-500">Tổng tài khoản con</div>
          <div className="mt-1 font-mono text-2xl font-semibold tabular-nums text-slate-900">
            {accounts.length}
          </div>
          <div className="mt-0.5 text-xs text-slate-500">
            {accounts.filter((a) => a.status === 'ACTIVE').length} đang hoạt động
          </div>
        </div>
        {DANH_SACH_THE_LOAI.map((cat, idx) => (
          <div key={cat} className="rounded-lg border border-slate-200 bg-white p-4">
            <div className="text-xs font-medium text-slate-500">
              {idx + 1}. {TEN_THE_LOAI_HO_SO[cat]}
            </div>
            <div className="mt-1 font-mono text-2xl font-semibold tabular-nums text-[#1E3A5F]">
              {templatesByCategory[cat].length}
            </div>
            <div className="mt-0.5 text-xs text-slate-500">biểu mẫu Cloud hiệu lực</div>
          </div>
        ))}
      </div>

      {error && (
        <div className="rounded-md border border-red-200 bg-red-50 px-4 py-3 text-sm text-red-800">
          {error}
        </div>
      )}

      {notice && (
        <div className="rounded-md border border-emerald-200 bg-emerald-50 px-4 py-3 text-sm text-emerald-900 flex items-center justify-between gap-4">
          <span className="flex items-center gap-2">
            <CheckCircle2 className="h-4 w-4 text-emerald-700 shrink-0" />
            {notice}
          </span>
          <button
            type="button"
            onClick={() => setNotice(null)}
            className="text-xs text-emerald-800 underline cursor-pointer"
          >
            Đóng
          </button>
        </div>
      )}

      {/* Biểu mẫu thêm / chỉnh sửa phân quyền tài khoản con */}
      {showForm && (
        <form
          onSubmit={handleSubmit}
          className="rounded-lg border border-slate-300 bg-white p-6 space-y-5"
        >
          <div className="flex items-center justify-between border-b border-slate-200 pb-3.5">
            <h3 className="text-base font-semibold text-slate-900">
              {editingId ? `Cập nhật phân quyền: ${email}` : 'Cấp quyền cho tài khoản Google con mới'}
            </h3>
            <button
              type="button"
              onClick={() => {
                setShowForm(false);
                resetForm();
              }}
              className="text-xs text-slate-500 hover:text-slate-900 cursor-pointer"
            >
              Đóng
            </button>
          </div>

          <div className="grid grid-cols-1 gap-4 md:grid-cols-4">
            <div className="md:col-span-2">
              <label className="block text-xs font-medium text-slate-700 mb-1.5">
                Email Google của tài khoản con *
              </label>
              <input
                type="email"
                className={`${inputCls} ${editingId ? 'bg-slate-50 text-slate-500' : ''}`}
                placeholder="VD: nhanvien.phaply@gmail.com"
                value={email}
                onChange={(e) => setEmail(e.target.value)}
                disabled={Boolean(editingId)}
                required
              />
            </div>

            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1.5">
                Họ tên / Bộ phận
              </label>
              <input
                type="text"
                className={inputCls}
                placeholder="VD: Nguyễn Văn A - Phòng Kế toán"
                value={displayName}
                onChange={(e) => setDisplayName(e.target.value)}
              />
            </div>

            <div className="grid grid-cols-2 gap-3">
              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1.5">
                  Vai trò
                </label>
                <select
                  className={inputCls}
                  value={role}
                  onChange={(e) => setRole(e.target.value as 'SUB_USER' | 'MANAGER')}
                >
                  <option value="SUB_USER">Chuyên viên</option>
                  <option value="MANAGER">Trưởng nhóm</option>
                </select>
              </div>
              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1.5">
                  Trạng thái
                </label>
                <select
                  className={inputCls}
                  value={status}
                  onChange={(e) => setStatus(e.target.value as 'ACTIVE' | 'SUSPENDED')}
                >
                  <option value="ACTIVE">Đang hoạt động</option>
                  <option value="SUSPENDED">Tạm khóa</option>
                </select>
              </div>
            </div>
          </div>

          {/* Chọn thể loại hồ sơ được phép dùng */}
          <div className="space-y-2.5">
            <div className="text-xs font-semibold text-slate-800">
              1. Thể loại hồ sơ được cấp quyền sử dụng *
            </div>
            <div className="grid grid-cols-1 gap-3 md:grid-cols-3">
              {DANH_SACH_THE_LOAI.map((cat, idx) => {
                const checked = allowedCategories.includes(cat);
                return (
                  <label
                    key={cat}
                    className={`flex items-start gap-3 rounded-lg border p-3.5 cursor-pointer transition-colors ${
                      checked
                        ? 'border-[#1E3A5F] bg-[#1E3A5F]/[0.03]'
                        : 'border-slate-200 bg-white hover:bg-slate-50'
                    }`}
                  >
                    <input
                      type="checkbox"
                      className="mt-0.5 h-4 w-4 accent-[#1E3A5F]"
                      checked={checked}
                      onChange={() => toggleCategory(cat)}
                    />
                    <div className="min-w-0 flex-1">
                      <div className="text-sm font-semibold text-slate-900">
                        {idx + 1}. {TEN_THE_LOAI_HO_SO[cat]}
                      </div>
                      <p className="mt-0.5 text-xs text-slate-500 leading-relaxed">
                        {MO_TA_THE_LOAI_HO_SO[cat]}
                      </p>
                      <div className="mt-1.5 font-mono text-[11px] text-slate-600">
                        {templatesByCategory[cat].length} biểu mẫu Cloud
                      </div>
                    </div>
                  </label>
                );
              })}
            </div>
          </div>

          {/* Phạm vi chi tiết biểu mẫu */}
          <div className="space-y-3 rounded-lg border border-slate-200 bg-slate-50/70 p-4">
            <div className="text-xs font-semibold text-slate-800">
              2. Phạm vi biểu mẫu trong các thể loại đã chọn
            </div>
            <div className="flex flex-wrap gap-6 text-sm">
              <label className="inline-flex items-center gap-2 cursor-pointer text-slate-800">
                <input
                  type="radio"
                  name="templateScope"
                  className="h-4 w-4 accent-[#1E3A5F]"
                  checked={allowAllInCategories}
                  onChange={() => setAllowAllInCategories(true)}
                />
                <span>
                  Dùng <strong>toàn bộ</strong> biểu mẫu hiệu lực thuộc các thể loại đã chọn (tự động cập nhật khi nạp mẫu mới)
                </span>
              </label>
              <label className="inline-flex items-center gap-2 cursor-pointer text-slate-800">
                <input
                  type="radio"
                  name="templateScope"
                  className="h-4 w-4 accent-[#1E3A5F]"
                  checked={!allowAllInCategories}
                  onChange={() => setAllowAllInCategories(false)}
                />
                <span>Chỉ định từng biểu mẫu cụ thể</span>
              </label>
            </div>

            {!allowAllInCategories && (
              <div className="mt-3 space-y-3 border-t border-slate-200 pt-3">
                {allowedCategories.length === 0 ? (
                  <p className="text-xs text-slate-500">
                    Hãy chọn ít nhất 01 thể loại hồ sơ ở mục 1 trước khi chỉ định từng biểu mẫu.
                  </p>
                ) : (
                  allowedCategories.map((cat) => {
                    const list = templatesByCategory[cat];
                    return (
                      <div key={cat} className="rounded-md border border-slate-200 bg-white p-3 space-y-2">
                        <div className="flex items-center justify-between gap-2">
                          <span className="text-xs font-semibold text-slate-800">
                            {TEN_THE_LOAI_HO_SO[cat]} ({list.length})
                          </span>
                          {list.length > 0 && (
                            <div className="flex items-center gap-3 text-xs">
                              <button
                                type="button"
                                onClick={() => handleSelectAllInCategory(cat)}
                                className="text-[#1E3A5F] hover:underline cursor-pointer"
                              >
                                Chọn hết
                              </button>
                              <button
                                type="button"
                                onClick={() => handleClearCategoryTemplates(cat)}
                                className="text-slate-500 hover:text-slate-900 cursor-pointer"
                              >
                                Bỏ chọn
                              </button>
                            </div>
                          )}
                        </div>
                        {list.length === 0 ? (
                          <p className="text-xs text-slate-500">
                            Chưa có biểu mẫu Cloud hiệu lực nào trong thể loại này.
                          </p>
                        ) : (
                          <div className="grid grid-cols-1 gap-2 sm:grid-cols-2">
                            {list.map((tpl) => (
                              <label
                                key={tpl.id}
                                className="inline-flex items-start gap-2 text-xs text-slate-700 cursor-pointer"
                              >
                                <input
                                  type="checkbox"
                                  className="mt-0.5 h-3.5 w-3.5 accent-[#1E3A5F]"
                                  checked={allowedTemplateIds.includes(tpl.id)}
                                  onChange={() => toggleTemplateId(tpl.id)}
                                />
                                <span className="leading-snug">
                                  {tpl.ten_bieu_mau}{' '}
                                  <span className="font-mono text-slate-400">({tpl.phien_ban})</span>
                                </span>
                              </label>
                            ))}
                          </div>
                        )}
                      </div>
                    );
                  })
                )}
              </div>
            )}
          </div>

          <div>
            <label className="block text-xs font-medium text-slate-700 mb-1.5">
              Ghi chú nội bộ
            </label>
            <input
              type="text"
              className={inputCls}
              placeholder="VD: Nhân viên phụ trách hồ sơ BHXH và Thuế khu vực TP.HCM"
              value={notes}
              onChange={(e) => setNotes(e.target.value)}
            />
          </div>

          <div className="flex justify-end gap-2.5 pt-2">
            <button
              type="button"
              onClick={() => {
                setShowForm(false);
                resetForm();
              }}
              className="rounded-md border border-slate-300 bg-white px-4 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 cursor-pointer"
            >
              Hủy
            </button>
            <button
              type="submit"
              disabled={saving}
              className="inline-flex items-center gap-1.5 rounded-md bg-[#1E3A5F] px-5 py-2 text-xs font-medium text-white hover:bg-[#162C49] disabled:opacity-50 cursor-pointer"
            >
              <Plus className="h-3.5 w-3.5" />
              {saving ? 'Đang lưu phân quyền...' : editingId ? 'Lưu thay đổi' : 'Cấp quyền tài khoản'}
            </button>
          </div>
        </form>
      )}

      {/* Bảng danh sách tài khoản con */}
      <div className="overflow-x-auto rounded-lg border border-slate-200 bg-white">
        <table className="w-full table-auto text-left text-sm">
          <thead className="border-b border-slate-200 bg-slate-50 text-xs font-semibold text-slate-600">
            <tr>
              <th className="px-4 py-3 min-w-[230px]">Tài khoản Google con</th>
              <th className="px-3.5 py-3 min-w-[240px]">Thể loại & Phạm vi mẫu được cấp</th>
              <th className="px-3.5 py-3 whitespace-nowrap">Trạng thái</th>
              <th className="px-4 py-3 text-right whitespace-nowrap">Thao tác</th>
            </tr>
          </thead>
          <tbody className="divide-y divide-slate-200">
            {loading ? (
              <tr>
                <td colSpan={4} className="px-4 py-10 text-center text-slate-500">
                  Đang tải danh sách tài khoản con từ Cloud...
                </td>
              </tr>
            ) : accounts.length === 0 ? (
              <tr>
                <td colSpan={4} className="px-4 py-12 text-center">
                  <Users className="mx-auto h-7 w-7 text-slate-300" />
                  <p className="mt-2 text-sm font-medium text-slate-700">
                    Chưa có tài khoản con nào được cấp quyền
                  </p>
                  <p className="mt-1 text-xs text-slate-500">
                    Bấm "Thêm tài khoản con" và nhập Gmail của nhân sự để phân quyền sử dụng bộ mẫu Cloud.
                  </p>
                </td>
              </tr>
            ) : (
              accounts.map((acc) => {
                const isConfirming = confirmDeleteId === acc.id;
                return (
                  <tr key={acc.id} className="hover:bg-slate-50/50 align-top">
                    <td className="px-4 py-3.5">
                      <div className="font-semibold text-slate-900">{acc.email}</div>
                      <div className="mt-0.5 text-xs text-slate-500">
                        {acc.displayName || 'Chưa ghi tên hiển thị'} ·{' '}
                        {acc.role === 'MANAGER' ? 'Trưởng nhóm' : 'Chuyên viên'}
                      </div>
                      {acc.notes && (
                        <div className="mt-1 text-xs text-slate-500 italic">{acc.notes}</div>
                      )}
                    </td>
                    <td className="px-3.5 py-3.5 text-xs space-y-1">
                      <div className="font-medium text-slate-800">
                        {acc.allowedCategories.length > 0
                          ? acc.allowedCategories.map((c) => TEN_THE_LOAI_HO_SO[c]).join(' · ')
                          : 'Chưa chọn thể loại nào'}
                      </div>
                      <div className="text-slate-500">
                        {acc.allowAllInCategories
                          ? 'Toàn bộ biểu mẫu hiệu lực trong thể loại đã chọn'
                          : `Chỉ định riêng ${acc.allowedTemplateIds.length} biểu mẫu`}
                      </div>
                    </td>
                    <td className="px-3.5 py-3.5 text-xs font-medium whitespace-nowrap">
                      {acc.status === 'ACTIVE' ? (
                        <span className="text-emerald-700">Đang hoạt động</span>
                      ) : (
                        <span className="text-amber-700">Đang tạm khóa</span>
                      )}
                    </td>
                    <td className="px-4 py-3.5 whitespace-nowrap">
                      <div className="flex items-center justify-end gap-1.5">
                        <button
                          type="button"
                          onClick={() => openEditForm(acc)}
                          className="inline-flex items-center gap-1 rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 cursor-pointer"
                        >
                          <Edit3 className="h-3.5 w-3.5" />
                          Phân quyền
                        </button>
                        <button
                          type="button"
                          onClick={() => void handleToggleStatus(acc)}
                          className="inline-flex items-center gap-1 rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 cursor-pointer"
                        >
                          {acc.status === 'ACTIVE' ? (
                            <>
                              <Lock className="h-3.5 w-3.5" />
                              Tạm khóa
                            </>
                          ) : (
                            <>
                              <Unlock className="h-3.5 w-3.5" />
                              Mở khóa
                            </>
                          )}
                        </button>
                        {isConfirming ? (
                          <div className="inline-flex items-center gap-1.5 pl-1">
                            <button
                              type="button"
                              onClick={() => void handleDelete(acc)}
                              className="rounded bg-red-700 px-2.5 py-1.5 text-xs font-medium text-white hover:bg-red-800 cursor-pointer"
                            >
                              Xác nhận xóa
                            </button>
                            <button
                              type="button"
                              onClick={() => setConfirmDeleteId(null)}
                              className="text-xs text-slate-500 hover:text-slate-900 cursor-pointer"
                            >
                              Hủy
                            </button>
                          </div>
                        ) : (
                          <button
                            type="button"
                            onClick={() => setConfirmDeleteId(acc.id)}
                            className="rounded p-1.5 text-slate-400 hover:bg-red-50 hover:text-red-700 cursor-pointer"
                            title="Thu hồi quyền và xóa tài khoản con"
                          >
                            <Trash2 className="h-4 w-4" />
                          </button>
                        )}
                      </div>
                    </td>
                  </tr>
                );
              })
            )}
          </tbody>
        </table>
      </div>
    </div>
  );
};

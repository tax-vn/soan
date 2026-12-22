import React, { useCallback, useEffect, useMemo, useState } from 'react';
import {
  BookOpen,
  FileCheck2,
  FileSpreadsheet,
  Files,
  FolderKanban,
  Menu,
  Save,
  ShieldCheck,
  X,
} from 'lucide-react';
import { DossierForm, type DossierTabKey } from './components/DossierForm';
import { DossierList } from './components/DossierList';
import { ExportPreview } from './components/ExportPreview';
import { FieldGuide } from './components/FieldGuide';
import { OfflineIndicator } from './components/OfflineIndicator';
import { PWAInstallButton } from './components/PWAInstallButton';
import { TemplateManager } from './components/TemplateManager';
import { DANH_MUC_VSIC, STANDARD_FIELD_KEYS, type VsicCatalogItem } from './data/catalogs';
import type { BieuMauWord, HoSoKhachHang } from './types/dossier';
import {
  clearAllLocalData,
  clearCustomVsicCatalog,
  createBlankDossier,
  createSampleDossier,
  deleteDossier,
  deleteTemplate,
  getAllDossiers,
  getAllTemplates,
  getCustomVsicCatalog,
  saveCustomVsicCatalog,
  saveDossier,
  saveTemplate,
  seedInitialLocalData,
} from './utils/localDb';
import { buildDefaultTemplates } from './utils/sampleDocxBuilder';
import { kiemTraHopLeHoSo, TEN_LOAI_HINH } from './utils/vietnamese';

type WorkspaceSection = 'soan_ho_so' | 'xem_xuat' | 'mau_word' | 'kho_ho_so' | 'huong_dan';

const NAV_ITEMS: Array<{
  key: WorkspaceSection;
  label: string;
  icon: React.FC<{ className?: string }>;
}> = [
  { key: 'soan_ho_so', label: 'Soạn hồ sơ', icon: FileSpreadsheet },
  { key: 'xem_xuat', label: 'Xem trước & Xuất', icon: FileCheck2 },
  { key: 'mau_word', label: 'Kho mẫu Word', icon: Files },
  { key: 'kho_ho_so', label: 'Hồ sơ khách hàng', icon: FolderKanban },
  { key: 'huong_dan', label: 'Hướng dẫn gắn thẻ', icon: BookOpen },
];

const DEFAULT_VSIC_SOURCE = 'Danh mục QĐ 36/2025/QĐ-TTg (mặc định)';

export default function App() {
  const [section, setSection] = useState<WorkspaceSection>('soan_ho_so');
  const [activeTab, setActiveTab] = useState<DossierTabKey>('doanh_nghiep');
  const [dossiers, setDossiers] = useState<HoSoKhachHang[]>([]);
  const [templates, setTemplates] = useState<BieuMauWord[]>([]);
  const [activeDossierId, setActiveDossierId] = useState<string>('');
  const [vsicCatalog, setVsicCatalog] = useState<VsicCatalogItem[]>(DANH_MUC_VSIC);
  const [vsicCatalogSource, setVsicCatalogSource] = useState<string>(DEFAULT_VSIC_SOURCE);
  const [isCustomVsicCatalog, setIsCustomVsicCatalog] = useState<boolean>(false);
  const [loading, setLoading] = useState(true);
  const [saveNotice, setSaveNotice] = useState<string | null>(null);
  const [mobileMenuOpen, setMobileMenuOpen] = useState(false);
  const [sessionOnly, setSessionOnly] = useState(false);
  const [confirmWipe, setConfirmWipe] = useState(false);

  // Khởi nạp dữ liệu cục bộ từ IndexedDB (tự chuyển sang RAM nếu trình duyệt chặn IndexedDB)
  useEffect(() => {
    let mounted = true;
    Promise.all([seedInitialLocalData(), getCustomVsicCatalog().catch(() => null)])
      .then(([{ dossiers: ds, templates: tpls }, storedVsic]) => {
        if (!mounted) return;
        setDossiers(ds);
        setTemplates(tpls);
        if (ds.length > 0) setActiveDossierId(ds[0].id);
        if (storedVsic && storedVsic.items.length > 0) {
          setVsicCatalog(storedVsic.items);
          setVsicCatalogSource(storedVsic.sourceName);
          setIsCustomVsicCatalog(true);
        }
      })
      .catch(() => {
        if (!mounted) return;
        const fallbackDossier = createSampleDossier();
        const fallbackTemplates = buildDefaultTemplates();
        setSessionOnly(true);
        setDossiers([fallbackDossier]);
        setTemplates(fallbackTemplates);
        setActiveDossierId(fallbackDossier.id);
      })
      .finally(() => {
        if (mounted) setLoading(false);
      });
    return () => {
      mounted = false;
    };
  }, []);

  const activeDossier = useMemo(
    () => dossiers.find((d) => d.id === activeDossierId) || dossiers[0] || null,
    [dossiers, activeDossierId]
  );

  // Kiểm tra hợp lệ nghiệp vụ thời gian thực
  const validationResults = useMemo(
    () => (activeDossier ? kiemTraHopLeHoSo(activeDossier) : []),
    [activeDossier]
  );

  const errorCount = useMemo(
    () => validationResults.filter((v) => v.muc_do === 'LOI').length,
    [validationResults]
  );

  // Tự động phát hiện các trường tùy biến {{...}} ngoài danh mục chuẩn từ tất cả file Word đang hiệu lực
  const customDetectedFields = useMemo(() => {
    const customSet = new Set<string>();
    templates
      .filter((t) => t.trang_thai === 'HIEU_LUC')
      .forEach((tpl) => {
        tpl.truong_phat_hien.forEach((key) => {
          if (!STANDARD_FIELD_KEYS.has(key)) {
            customSet.add(key);
          }
        });
      });
    return Array.from(customSet);
  }, [templates]);

  // Lưu thay đổi hồ sơ cục bộ tức thì (hoặc chỉ trong RAM nếu bật chế độ phiên làm việc)
  const handleDossierChange = useCallback(
    (updated: HoSoKhachHang) => {
      const stamped: HoSoKhachHang = {
        ...updated,
        ten_hien_thi:
          updated.doanh_nghiep.ten_cong_ty.trim() || updated.ten_hien_thi || 'Hồ sơ chưa đặt tên',
        ngay_cap_nhat: new Date().toISOString(),
      };
      setDossiers((prev) => prev.map((d) => (d.id === stamped.id ? stamped : d)));
      if (!sessionOnly) {
        void saveDossier(stamped);
      }
    },
    [sessionOnly]
  );

  const handleExplicitSave = async () => {
    if (!activeDossier) return;
    if (sessionOnly) {
      setSaveNotice('Đang ở chế độ phiên (RAM)');
      setTimeout(() => setSaveNotice(null), 2200);
      return;
    }
    await saveDossier(activeDossier);
    setSaveNotice('Đã lưu cục bộ');
    setTimeout(() => setSaveNotice(null), 2000);
  };

  const handleCreateNewDossier = async () => {
    const fresh = createBlankDossier();
    if (sessionOnly) {
      setDossiers((prev) => [fresh, ...prev]);
    } else {
      await saveDossier(fresh);
      const refreshed = await getAllDossiers();
      setDossiers(refreshed);
    }
    setActiveDossierId(fresh.id);
    setSection('soan_ho_so');
    setActiveTab('doanh_nghiep');
  };

  const handleDuplicateDossier = async (source: HoSoKhachHang) => {
    const now = new Date().toISOString();
    const cloned: HoSoKhachHang = {
      ...JSON.parse(JSON.stringify(source)),
      id: `hs_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
      ten_hien_thi: `${source.doanh_nghiep.ten_cong_ty || source.ten_hien_thi} (Bản sao)`,
      doanh_nghiep: {
        ...source.doanh_nghiep,
        ten_cong_ty: source.doanh_nghiep.ten_cong_ty
          ? `${source.doanh_nghiep.ten_cong_ty} (BẢN SAO)`
          : '',
        ngay_ky: now.slice(0, 10),
      },
      ngay_tao: now,
      ngay_cap_nhat: now,
    };
    if (sessionOnly) {
      setDossiers((prev) => [cloned, ...prev]);
    } else {
      await saveDossier(cloned);
      const refreshed = await getAllDossiers();
      setDossiers(refreshed);
    }
    setActiveDossierId(cloned.id);
    setSection('soan_ho_so');
    setActiveTab('doanh_nghiep');
  };

  const handleDeleteDossier = async (id: string) => {
    if (sessionOnly) {
      const remaining = dossiers.filter((d) => d.id !== id);
      setDossiers(remaining);
      if (activeDossierId === id && remaining.length > 0) {
        setActiveDossierId(remaining[0].id);
      }
      return;
    }
    await deleteDossier(id);
    const refreshed = await getAllDossiers();
    setDossiers(refreshed);
    if (activeDossierId === id && refreshed.length > 0) {
      setActiveDossierId(refreshed[0].id);
    }
  };

  const handleImportDossiers = async (list: HoSoKhachHang[]) => {
    if (sessionOnly) {
      setDossiers((prev) => {
        const byId = new Map(prev.map((d) => [d.id, d]));
        list.forEach((item) => byId.set(item.id, item));
        return Array.from(byId.values());
      });
      if (list.length > 0) setActiveDossierId(list[0].id);
      return;
    }
    for (const item of list) {
      await saveDossier(item);
    }
    const refreshed = await getAllDossiers();
    setDossiers(refreshed);
    if (refreshed.length > 0) setActiveDossierId(refreshed[0].id);
  };

  const handleSaveTemplate = async (tpl: BieuMauWord) => {
    if (sessionOnly) {
      setTemplates((prev) => {
        const exists = prev.some((t) => t.id === tpl.id);
        return exists ? prev.map((t) => (t.id === tpl.id ? tpl : t)) : [tpl, ...prev];
      });
      return;
    }
    await saveTemplate(tpl);
    const refreshed = await getAllTemplates();
    setTemplates(refreshed);
  };

  const handleDeleteTemplate = async (id: string) => {
    if (sessionOnly) {
      setTemplates((prev) => prev.filter((t) => t.id !== id));
      return;
    }
    await deleteTemplate(id);
    const refreshed = await getAllTemplates();
    setTemplates(refreshed);
  };

  const handleRestoreDefaultTemplates = async () => {
    const defaults = buildDefaultTemplates();
    if (sessionOnly) {
      setTemplates((prev) => {
        const byId = new Map(prev.map((t) => [t.id, t]));
        defaults.forEach((d) => byId.set(d.id, d));
        return Array.from(byId.values());
      });
      return;
    }
    for (const tpl of defaults) {
      await saveTemplate(tpl);
    }
    const refreshed = await getAllTemplates();
    setTemplates(refreshed);
  };

  const handleImportVsicCatalog = async (sourceName: string, items: VsicCatalogItem[]) => {
    setVsicCatalog(items);
    setVsicCatalogSource(sourceName);
    setIsCustomVsicCatalog(true);
    if (!sessionOnly) {
      await saveCustomVsicCatalog(sourceName, items);
    }
  };

  const handleResetVsicCatalog = async () => {
    setVsicCatalog(DANH_MUC_VSIC);
    setVsicCatalogSource(DEFAULT_VSIC_SOURCE);
    setIsCustomVsicCatalog(false);
    if (!sessionOnly) {
      await clearCustomVsicCatalog();
    }
  };

  const handleWipeAllLocalData = async () => {
    await clearAllLocalData();
    const freshDossier = createSampleDossier();
    const freshTemplates = buildDefaultTemplates();
    if (!sessionOnly) {
      await saveDossier(freshDossier);
      for (const tpl of freshTemplates) {
        await saveTemplate(tpl);
      }
    }
    setDossiers([freshDossier]);
    setTemplates(freshTemplates);
    setVsicCatalog(DANH_MUC_VSIC);
    setVsicCatalogSource(DEFAULT_VSIC_SOURCE);
    setIsCustomVsicCatalog(false);
    setActiveDossierId(freshDossier.id);
    setConfirmWipe(false);
    setSaveNotice('Đã xóa sạch dữ liệu trên máy');
    setTimeout(() => setSaveNotice(null), 2500);
  };

  const activeSectionLabel =
    NAV_ITEMS.find((n) => n.key === section)?.label || 'Soạn hồ sơ';

  if (loading) {
    return (
      <div className="min-h-screen bg-[#F8FAFC] flex items-center justify-center p-8">
        <div className="w-full max-w-md space-y-3">
          <div className="h-5 w-48 rounded bg-slate-200" />
          <div className="h-4 w-72 rounded bg-slate-200/70" />
        </div>
      </div>
    );
  }

  return (
    <div className="min-h-screen bg-[#F8FAFC] text-slate-900 flex">
      {/* Thanh điều hướng bên trái (256px cố định trên desktop) */}
      <aside
        className={`no-print fixed inset-y-0 left-0 z-30 flex w-64 shrink-0 flex-col border-r border-slate-200 bg-white transition-transform lg:static lg:translate-x-0 ${
          mobileMenuOpen ? 'translate-x-0' : '-translate-x-full'
        }`}
      >
        <div className="flex h-14 items-center justify-between border-b border-slate-200 px-5">
          <div className="flex items-center gap-2.5 min-w-0">
            <img
              src="./favicon.svg"
              alt="Biểu tượng Soạn Hồ Sơ ĐKDN"
              className="h-7 w-7 shrink-0 rounded-md"
            />
            <span className="font-display text-base font-bold tracking-tight text-[#1E3A5F] whitespace-nowrap">
              Soạn Hồ Sơ ĐKDN
            </span>
          </div>
          <button
            type="button"
            onClick={() => setMobileMenuOpen(false)}
            className="lg:hidden p-1 text-slate-500 hover:text-slate-900"
            aria-label="Đóng menu"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        {/* Bộ chọn nhanh hồ sơ khách hàng đang làm việc */}
        {activeDossier && (
          <div className="border-b border-slate-200 px-4 py-3.5">
            <label className="block text-xs font-medium text-slate-500 mb-1.5">
              Hồ sơ đang soạn
            </label>
            <select
              className="w-full rounded-md border border-slate-300 bg-slate-50 px-2.5 py-1.5 text-xs font-medium text-slate-900 focus:border-[#1E3A5F] focus:bg-white focus:outline-none"
              value={activeDossier.id}
              onChange={(e) => setActiveDossierId(e.target.value)}
            >
              {dossiers.map((d) => (
                <option key={d.id} value={d.id}>
                  {d.doanh_nghiep.ten_cong_ty || d.ten_hien_thi}
                </option>
              ))}
            </select>
            <div className="mt-1.5 text-xs text-slate-500 truncate">
              {TEN_LOAI_HINH[activeDossier.doanh_nghiep.loai_hinh]}
            </div>
          </div>
        )}

        <nav className="flex-1 space-y-1 px-3 py-4">
          {NAV_ITEMS.map((item) => {
            const Icon = item.icon;
            const active = section === item.key;
            return (
              <button
                key={item.key}
                type="button"
                onClick={() => {
                  setSection(item.key);
                  setMobileMenuOpen(false);
                }}
                className={`flex w-full items-center justify-between rounded-md px-3 py-2.5 text-sm font-medium transition-colors whitespace-nowrap cursor-pointer ${
                  active
                    ? 'bg-[#1E3A5F] text-white'
                    : 'text-slate-700 hover:bg-slate-100 hover:text-slate-900'
                }`}
              >
                <span className="flex items-center gap-2.5">
                  <Icon className="h-4 w-4 shrink-0" />
                  <span>{item.label}</span>
                </span>
                {item.key === 'xem_xuat' && errorCount > 0 && (
                  <span
                    className={`font-mono text-xs tabular-nums ${
                      active ? 'text-amber-200' : 'text-red-700'
                    }`}
                  >
                    {errorCount} lỗi
                  </span>
                )}
                {item.key === 'mau_word' && (
                  <span
                    className={`font-mono text-xs tabular-nums ${
                      active ? 'text-slate-200' : 'text-slate-400'
                    }`}
                  >
                    {templates.filter((t) => t.trang_thai === 'HIEU_LUC').length}
                  </span>
                )}
              </button>
            );
          })}
        </nav>

        {/* Ghi chú bảo mật dữ liệu cục bộ & kiểm soát phiên làm việc */}
        <div className="border-t border-slate-200 px-4 py-3.5 text-xs text-slate-500 leading-relaxed space-y-2.5">
          <div className="flex items-center gap-1.5 font-medium text-slate-700">
            <ShieldCheck className="h-3.5 w-3.5 text-[#1E3A5F] shrink-0" />
            <span>{sessionOnly ? 'Chế độ chỉ lưu trong phiên' : 'Lưu trữ 100% cục bộ'}</span>
          </div>
          <p>
            {sessionOnly
              ? 'Mọi thay đổi chỉ nằm trong bộ nhớ tạm (RAM) và tự mất khi đóng trình duyệt.'
              : 'CCCD, địa chỉ và mẫu Word chỉ lưu trên máy này, không gửi ra ngoài.'}
          </p>

          <label className="flex items-center gap-2 text-slate-700 cursor-pointer pt-0.5">
            <input
              type="checkbox"
              checked={sessionOnly}
              onChange={(e) => setSessionOnly(e.target.checked)}
              className="h-3.5 w-3.5 accent-[#1E3A5F]"
            />
            <span>Chỉ lưu trong phiên (RAM)</span>
          </label>

          {confirmWipe ? (
            <div className="flex items-center gap-2 pt-1">
              <button
                type="button"
                onClick={handleWipeAllLocalData}
                className="rounded bg-red-700 px-2.5 py-1 text-xs font-medium text-white hover:bg-red-800 whitespace-nowrap cursor-pointer"
              >
                Xác nhận xóa hết
              </button>
              <button
                type="button"
                onClick={() => setConfirmWipe(false)}
                className="text-xs text-slate-500 hover:text-slate-900 cursor-pointer"
              >
                Hủy
              </button>
            </div>
          ) : (
            <button
              type="button"
              onClick={() => setConfirmWipe(true)}
              className="text-xs font-medium text-slate-500 hover:text-red-700 underline underline-offset-2 cursor-pointer"
            >
              Xóa sạch dữ liệu trên máy này
            </button>
          )}
        </div>
      </aside>

      {/* Lớp phủ mobile */}
      {mobileMenuOpen && (
        <div
          className="no-print fixed inset-0 z-20 bg-slate-900/30 lg:hidden"
          onClick={() => setMobileMenuOpen(false)}
        />
      )}

      {/* Khu vực làm việc chính */}
      <div className="flex min-w-0 flex-1 flex-col">
        {/* Thanh đầu trang sạch gọn: Breadcrumb (trái) + 2 nút thao tác chính (phải) */}
        <header className="no-print sticky top-0 z-10 flex h-14 items-center justify-between gap-6 border-b border-slate-200 bg-white px-6">
          <div className="flex min-w-0 items-center gap-3">
            <button
              type="button"
              onClick={() => setMobileMenuOpen(true)}
              className="lg:hidden p-1.5 text-slate-600 hover:text-slate-900"
              aria-label="Mở menu"
            >
              <Menu className="h-5 w-5" />
            </button>
            <div className="flex min-w-0 items-center gap-2 text-sm text-slate-500">
              <span className="truncate font-medium text-slate-900 max-w-[260px] sm:max-w-[380px]">
                {activeDossier?.doanh_nghiep.ten_cong_ty ||
                  activeDossier?.ten_hien_thi ||
                  'Hồ sơ mới'}
              </span>
              <span aria-hidden="true">/</span>
              <span className="whitespace-nowrap text-slate-600">{activeSectionLabel}</span>
            </div>
          </div>

          <div className="flex items-center gap-2.5 shrink-0">
            {saveNotice && (
              <span className="text-xs font-medium text-emerald-700 whitespace-nowrap">
                {saveNotice}
              </span>
            )}
            <PWAInstallButton />
            <button
              type="button"
              onClick={handleExplicitSave}
              className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3.5 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap shrink-0 cursor-pointer"
            >
              <Save className="h-3.5 w-3.5" />
              Lưu hồ sơ
            </button>
            {section !== 'xem_xuat' && (
              <button
                type="button"
                onClick={() => setSection('xem_xuat')}
                className="inline-flex items-center gap-1.5 rounded-md bg-[#1E3A5F] px-4 py-2 text-xs font-medium text-white hover:bg-[#162C49] whitespace-nowrap shrink-0 cursor-pointer"
              >
                Xem trước & Xuất
              </button>
            )}
          </div>
        </header>

        {/* Nội dung chính */}
        <main className="mx-auto w-full max-w-[1440px] flex-1 px-5 sm:px-6 lg:px-8 py-6">
          {section === 'soan_ho_so' && activeDossier && (
            <DossierForm
              dossier={activeDossier}
              onChange={handleDossierChange}
              validationResults={validationResults}
              customDetectedFields={customDetectedFields}
              activeTab={activeTab}
              onTabChange={setActiveTab}
              onGoToExport={() => setSection('xem_xuat')}
              vsicCatalog={vsicCatalog}
              vsicCatalogSource={vsicCatalogSource}
              isCustomVsicCatalog={isCustomVsicCatalog}
              onImportVsicCatalog={handleImportVsicCatalog}
              onResetVsicCatalog={handleResetVsicCatalog}
            />
          )}

          {section === 'xem_xuat' && activeDossier && (
            <ExportPreview
              dossier={activeDossier}
              templates={templates}
              validationResults={validationResults}
              onJumpToTab={(tab) => {
                setActiveTab(tab);
                setSection('soan_ho_so');
              }}
            />
          )}

          {section === 'mau_word' && (
            <TemplateManager
              templates={templates}
              onSaveTemplate={handleSaveTemplate}
              onDeleteTemplate={handleDeleteTemplate}
              onRestoreDefaults={handleRestoreDefaultTemplates}
            />
          )}

          {section === 'kho_ho_so' && (
            <DossierList
              dossiers={dossiers}
              activeDossierId={activeDossierId}
              onSelect={(id) => {
                setActiveDossierId(id);
                setSection('soan_ho_so');
              }}
              onCreateNew={handleCreateNewDossier}
              onDuplicate={handleDuplicateDossier}
              onDelete={handleDeleteDossier}
              onImportJson={handleImportDossiers}
            />
          )}

          {section === 'huong_dan' && <FieldGuide />}
        </main>
      </div>
      <OfflineIndicator />
    </div>
  );
}

import React, { useMemo, useRef, useState } from 'react';
import {
  Calculator,
  CalendarDays,
  ChevronDown,
  ChevronUp,
  Download,
  FileSpreadsheet,
  Plus,
  Printer,
  RotateCcw,
  Scale,
  Settings2,
  Trash2,
  Upload,
  UserPlus,
  Users,
} from 'lucide-react';
import type { HoSoKhachHang } from '../types/dossier';
import type {
  CheDoMucTieuQuyLuong,
  CheDoThu7,
  CheDoThueTNCN,
  DieuChinhLuongThang,
  KyHieuChamCong,
  NhanSuBangLuong,
  ThamSoBaoHiemThue,
  ThongTinBangLuongNam,
} from '../types/payroll';
import {
  DEFAULT_THAM_SO_BH_THUE,
  canBangChenhLechVaoThangCuoi,
  createDefaultPayrollConfig,
  cycleChamCongCode,
  displayChamCongCode,
  formatVnd,
  generateDefaultTimesheetCodes,
  getDayOfWeek,
  getDaysInMonth,
  getDefaultVietnamHolidays,
  getTimesheetKey,
  getWeekdayShortLabel,
  goiYNhanSuTuHoSo,
  isEmployeeActiveInMonth,
  phanBoQuyLuongTuDong,
  serializeTimesheetCodes,
  suggestRoleCoefficient,
  tinhToanBangLuongNam,
} from '../utils/payrollEngine';
import {
  downloadPayrollEmployeeTemplate,
  exportPayrollWorkbookToExcel,
  parsePayrollEmployeesFromExcel,
} from '../utils/payrollExcel';
import { PayrollPrintView, type PayrollPrintMode } from './PayrollPrintView';

type PayrollSubTab = 'setup' | 'timesheet' | 'payroll' | 'summary';

interface PayrollWorkspaceProps {
  dossier: HoSoKhachHang;
  onChange: (updated: HoSoKhachHang) => void;
}

const INPUT_CLASS =
  'w-full rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs text-slate-900 focus:border-[#1E3A5F] focus:outline-none';

const COMPACT_NUM_INPUT =
  'w-24 rounded border border-slate-300 bg-white px-2 py-1 text-right font-mono text-xs tabular-nums text-slate-900 focus:border-[#1E3A5F] focus:outline-none';

export const PayrollWorkspace: React.FC<PayrollWorkspaceProps> = ({ dossier, onChange }) => {
  const [subTab, setSubTab] = useState<PayrollSubTab>('setup');
  const [selectedMonth, setSelectedMonth] = useState<number>(1);
  const [showStatutorySettings, setShowStatutorySettings] = useState<boolean>(false);
  const [printMode, setPrintMode] = useState<PayrollPrintMode | null>(null);
  const [notice, setNotice] = useState<{ type: 'ok' | 'warn' | 'err'; text: string } | null>(null);
  const [newHolidayInput, setNewHolidayInput] = useState('');
  const excelInputRef = useRef<HTMLInputElement | null>(null);

  // Tự động khởi tạo cấu hình mặc định nếu hồ sơ chưa có dữ liệu bang_luong
  const config: ThongTinBangLuongNam = useMemo(() => {
    if (dossier.bang_luong && Array.isArray(dossier.bang_luong.nhan_su)) {
      return {
        ...dossier.bang_luong,
        tham_so: {
          ...DEFAULT_THAM_SO_BH_THUE,
          ...(dossier.bang_luong.tham_so || {}),
        },
        cham_cong: dossier.bang_luong.cham_cong || {},
        dieu_chinh_thang: dossier.bang_luong.dieu_chinh_thang || {},
        ngay_nghi_le:
          Array.isArray(dossier.bang_luong.ngay_nghi_le) && dossier.bang_luong.ngay_nghi_le.length > 0
            ? dossier.bang_luong.ngay_nghi_le
            : getDefaultVietnamHolidays(dossier.bang_luong.nam || new Date().getFullYear()),
      };
    }
    return createDefaultPayrollConfig(dossier);
  }, [dossier]);

  const result = useMemo(() => tinhToanBangLuongNam(config), [config]);

  const commitConfig = (next: ThongTinBangLuongNam) => {
    onChange({
      ...dossier,
      bang_luong: next,
    });
  };

  const flashNotice = (type: 'ok' | 'warn' | 'err', text: string) => {
    setNotice({ type, text });
    window.setTimeout(() => {
      setNotice((prev) => (prev?.text === text ? null : prev));
    }, 4500);
  };

  // --- CÁC THAO TÁC NGÂN SÁCH & THAM SỐ ---
  const handleAutoAllocate = () => {
    if (config.nhan_su.length === 0) {
      flashNotice('warn', 'Vui lòng thêm tối thiểu 1 nhân sự trước khi tự phân bổ quỹ lương.');
      return;
    }
    if (config.tong_chi_phi_muc_tieu <= 0) {
      flashNotice('warn', 'Vui lòng nhập Tổng chi phí lương mục tiêu trong năm lớn hơn 0.');
      return;
    }
    const allocated = phanBoQuyLuongTuDong(config);
    commitConfig(allocated);
    flashNotice('ok', 'Đã tự động phân bổ quỹ lương theo chức danh, tháng 13 và khớp 100% mục tiêu năm.');
  };

  const handleReconcileDelta = () => {
    const reconciled = canBangChenhLechVaoThangCuoi(config);
    commitConfig(reconciled);
    flashNotice(
      'ok',
      `Đã cân bằng phần chênh lệch vào ${config.co_thang_13 ? 'Lương Tháng 13' : 'Tháng 12'}.`
    );
  };

  const handleYearChange = (newYear: number) => {
    commitConfig({
      ...config,
      nam: newYear,
      ngay_nghi_le: getDefaultVietnamHolidays(newYear),
      cham_cong: {}, // Sinh lại lịch chấm công theo năm mới
    });
  };

  const updateParam = <K extends keyof ThamSoBaoHiemThue>(key: K, val: number) => {
    commitConfig({
      ...config,
      tham_so: {
        ...config.tham_so,
        [key]: Number.isFinite(val) && val >= 0 ? val : 0,
      },
    });
  };

  // --- QUẢN LÝ NHÂN SỰ ---
  const handleSuggestFromDossier = () => {
    const suggested = goiYNhanSuTuHoSo(dossier, config.nhan_su);
    if (suggested.length === 0) {
      flashNotice(
        'warn',
        'Tất cả nhân sự từ hồ sơ doanh nghiệp (Người đại diện, Kế toán trưởng, Thành viên) đã có trong bảng lương hoặc chưa được khai báo.'
      );
      return;
    }
    commitConfig({
      ...config,
      nhan_su: [...config.nhan_su, ...suggested].slice(0, 100),
    });
    flashNotice('ok', `Đã nạp thêm ${suggested.length} nhân sự gợi ý từ hồ sơ doanh nghiệp.`);
  };

  const handleAddEmployee = () => {
    if (config.nhan_su.length >= 100) {
      flashNotice('warn', 'Hệ thống hỗ trợ tối đa 100 nhân sự trong một hồ sơ doanh nghiệp.');
      return;
    }
    const nextIdx = config.nhan_su.length + 1;
    const newEmp: NhanSuBangLuong = {
      id: `nv_${Date.now()}_${nextIdx}`,
      ma_nv: `NV${String(nextIdx).padStart(2, '0')}`,
      ho_ten: '',
      so_cccd: '',
      ma_so_thue: '',
      chuc_danh: 'Nhân viên',
      phong_ban: 'Văn phòng',
      he_so_chuc_danh: 1.0,
      tu_thang: 1,
      den_thang: 12,
      dong_bhxh: true,
      che_do_thue: 'LUY_TIEN',
      so_nguoi_phu_thuoc: 0,
      luong_co_ban: 8_000_000,
      pc_an_trua: 730_000,
      pc_dien_thoai: 300_000,
      pc_trang_phuc: 400_000,
      pc_xang_xe: 300_000,
      pc_khac_chiu_thue: 0,
    };
    commitConfig({
      ...config,
      nhan_su: [...config.nhan_su, newEmp],
    });
  };

  const handleUpdateEmployee = (empId: string, patch: Partial<NhanSuBangLuong>) => {
    commitConfig({
      ...config,
      nhan_su: config.nhan_su.map((e) => {
        if (e.id !== empId) return e;
        const merged = { ...e, ...patch };
        if (merged.tu_thang > merged.den_thang) {
          merged.den_thang = merged.tu_thang;
        }
        return merged;
      }),
    });
  };

  const handleDeleteEmployee = (empId: string) => {
    const nextChamCong: Record<string, string> = {};
    for (const [k, v] of Object.entries(config.cham_cong)) {
      if (!k.endsWith(`_${empId}`)) nextChamCong[k] = v;
    }
    const nextOverrides: Record<string, DieuChinhLuongThang> = {};
    for (const [k, v] of Object.entries(config.dieu_chinh_thang)) {
      if (!k.endsWith(`_${empId}`)) nextOverrides[k] = v;
    }
    commitConfig({
      ...config,
      nhan_su: config.nhan_su.filter((e) => e.id !== empId),
      cham_cong: nextChamCong,
      dieu_chinh_thang: nextOverrides,
    });
  };

  const handleImportExcelFile = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    try {
      const parsed = await parsePayrollEmployeesFromExcel(file, config.nhan_su.length);
      const remainingSlots = Math.max(0, 100 - config.nhan_su.length);
      const added = parsed.items.slice(0, remainingSlots);
      commitConfig({
        ...config,
        nhan_su: [...config.nhan_su, ...added],
      });
      const warnSuffix = parsed.warnings.length > 0 ? ` (${parsed.warnings[0]})` : '';
      flashNotice('ok', `Đã nhập ${added.length} nhân sự từ "${parsed.sourceName}"${warnSuffix}.`);
    } catch (err) {
      flashNotice('err', err instanceof Error ? err.message : 'Không thể đọc file Excel nhân sự.');
    }
  };

  // --- THAO TÁC BẢNG CHẤM CÔNG ---
  const handleToggleTimesheetCell = (month: number, empId: string, dayIndex: number) => {
    const summary = result.timesheetsByMonth[month]?.[empId];
    if (!summary || !summary.active) return;
    const nextCodes: KyHieuChamCong[] = [...summary.codes];
    nextCodes[dayIndex] = cycleChamCongCode(nextCodes[dayIndex]);
    const key = getTimesheetKey(month, empId);
    commitConfig({
      ...config,
      cham_cong: {
        ...config.cham_cong,
        [key]: serializeTimesheetCodes(nextCodes),
      },
    });
  };

  const handleResetTimesheetRow = (month: number, emp: NhanSuBangLuong) => {
    const key = getTimesheetKey(month, emp.id);
    const active = isEmployeeActiveInMonth(emp, month);
    const defaults = generateDefaultTimesheetCodes(
      config.nam,
      month,
      config.che_do_thu_7,
      config.ngay_nghi_le,
      active
    );
    commitConfig({
      ...config,
      cham_cong: {
        ...config.cham_cong,
        [key]: serializeTimesheetCodes(defaults),
      },
    });
  };

  const handleResetMonthTimesheet = (month: number) => {
    const nextMap = { ...config.cham_cong };
    for (const emp of config.nhan_su) {
      const key = getTimesheetKey(month, emp.id);
      const active = isEmployeeActiveInMonth(emp, month);
      nextMap[key] = serializeTimesheetCodes(
        generateDefaultTimesheetCodes(config.nam, month, config.che_do_thu_7, config.ngay_nghi_le, active)
      );
    }
    commitConfig({ ...config, cham_cong: nextMap });
    flashNotice('ok', `Đã sinh lại công chuẩn cho Tháng ${String(month).padStart(2, '0')}/${config.nam}.`);
  };

  const handleResetAllYearTimesheet = () => {
    commitConfig({ ...config, cham_cong: {} });
    flashNotice('ok', `Đã đặt lại toàn bộ bảng chấm công 12 tháng năm ${config.nam} theo lịch chuẩn.`);
  };

  // --- THAO TÁC CHỈNH TAY Ô LƯƠNG ---
  const handleUpdateSalaryOverride = (
    month: number,
    empId: string,
    field: keyof DieuChinhLuongThang,
    value: number | string
  ) => {
    const key = getTimesheetKey(month, empId);
    const prev = config.dieu_chinh_thang[key] || {};
    commitConfig({
      ...config,
      dieu_chinh_thang: {
        ...config.dieu_chinh_thang,
        [key]: {
          ...prev,
          [field]: value,
        },
      },
    });
  };

  const handleClearSalaryOverride = (month: number, empId: string) => {
    const key = getTimesheetKey(month, empId);
    const next = { ...config.dieu_chinh_thang };
    delete next[key];
    commitConfig({ ...config, dieu_chinh_thang: next });
  };

  // --- NGÀY LỄ ---
  const handleAddHoliday = () => {
    const cleaned = newHolidayInput.trim();
    if (!/^(0[1-9]|1[0-2])-(0[1-9]|[12]\d|3[01])$/.test(cleaned)) {
      flashNotice('warn', 'Nhập ngày lễ theo định dạng MM-DD (ví dụ: 04-30 hoặc 09-02).');
      return;
    }
    const nextHolidays = Array.from(new Set([...config.ngay_nghi_le, cleaned])).sort();
    commitConfig({ ...config, ngay_nghi_le: nextHolidays });
    setNewHolidayInput('');
  };

  const handleRemoveHoliday = (mmdd: string) => {
    commitConfig({
      ...config,
      ngay_nghi_le: config.ngay_nghi_le.filter((h) => h !== mmdd),
    });
  };

  // Nếu đang mở chế độ xem trước In / PDF khổ A4 ngang
  if (printMode) {
    return (
      <PayrollPrintView
        dossier={dossier}
        config={config}
        result={result}
        mode={printMode}
        onClose={() => setPrintMode(null)}
      />
    );
  }

  const delta = result.grandTotals.chenh_lech;
  const activePayrollMonth =
    selectedMonth === 13 && result.month13
      ? result.month13
      : result.months[Math.max(0, Math.min(11, selectedMonth - 1))];
  const tsMonth = Math.max(1, Math.min(12, selectedMonth === 13 ? 12 : selectedMonth));
  const tsDays = getDaysInMonth(config.nam, tsMonth);
  const tsMonthData = result.months[tsMonth - 1];
  const tsMap = result.timesheetsByMonth[tsMonth] || {};

  return (
    <div className="space-y-5">
      {/* Tiêu đề phân hệ & Thanh đối soát ngân sách năm (hiển thị xuyên suốt 4 tab) */}
      <div className="rounded-lg border border-slate-200 bg-white p-5">
        <div className="flex flex-wrap items-start justify-between gap-4 border-b border-slate-200 pb-4">
          <div className="min-w-0">
            <h1 className="font-display text-lg font-bold tracking-tight text-slate-900">
              Bảng chấm công &amp; Bảng lương năm {config.nam}
            </h1>
            <p className="text-xs text-slate-500 mt-1">
              Đơn vị: <span className="font-medium text-slate-800">{dossier.doanh_nghiep.ten_cong_ty || dossier.ten_hien_thi}</span>
              {dossier.doanh_nghiep.ma_so_doanh_nghiep ? (
                <> · MST: <span className="font-mono tabular-nums text-slate-800">{dossier.doanh_nghiep.ma_so_doanh_nghiep}</span></>
              ) : null}
              {' '}· {config.nhan_su.length} nhân sự
            </p>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              onClick={handleAutoAllocate}
              className="inline-flex items-center gap-1.5 rounded-md bg-[#1E3A5F] px-3.5 py-2 text-xs font-medium text-white hover:bg-[#162C49] cursor-pointer"
            >
              <Calculator className="h-3.5 w-3.5" />
              Tự phân bổ từ quỹ năm
            </button>
            {delta !== 0 && config.nhan_su.length > 0 && (
              <button
                type="button"
                onClick={handleReconcileDelta}
                className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 cursor-pointer"
              >
                <Scale className="h-3.5 w-3.5 text-[#1E3A5F]" />
                Cân phần chênh vào {config.co_thang_13 ? 'Tháng 13' : 'Tháng 12'}
              </button>
            )}
            <button
              type="button"
              onClick={() => exportPayrollWorkbookToExcel(dossier, config, result, { mode: 'FULL_YEAR' })}
              className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 cursor-pointer"
            >
              <FileSpreadsheet className="h-3.5 w-3.5 text-emerald-700" />
              Xuất trọn bộ Excel (.xlsx)
            </button>
          </div>
        </div>

        {/* 4 chỉ số đối soát tài chính cốt lõi */}
        <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4 pt-4">
          <div className="border-r-0 sm:border-r border-slate-200 pr-4">
            <div className="text-xs text-slate-500">
              Mục tiêu năm ({config.che_do_muc_tieu === 'TONG_GROSS' ? 'Tổng Gross' : 'Tổng chi phí DN'})
            </div>
            <div className="mt-1 font-mono text-lg font-bold tabular-nums text-slate-900">
              {formatVnd(result.grandTotals.muc_tieu)} <span className="text-xs font-normal text-slate-500">đ</span>
            </div>
          </div>

          <div className="border-r-0 lg:border-r border-slate-200 pr-4">
            <div className="text-xs text-slate-500">
              Tổng chi phí đã lập ({config.co_thang_13 ? '12 tháng + T13' : '12 tháng'})
            </div>
            <div className="mt-1 font-mono text-lg font-bold tabular-nums text-[#1E3A5F]">
              {formatVnd(result.grandTotals.so_tien_so_sanh_muc_tieu)}{' '}
              <span className="text-xs font-normal text-slate-500">đ</span>
            </div>
          </div>

          <div className="border-r-0 sm:border-r border-slate-200 pr-4">
            <div className="text-xs text-slate-500">Chênh lệch đối soát</div>
            <div
              className={`mt-1 font-mono text-lg font-bold tabular-nums ${
                delta === 0 ? 'text-emerald-700' : delta > 0 ? 'text-red-700' : 'text-amber-700'
              }`}
            >
              {delta > 0 ? `+${formatVnd(delta)}` : formatVnd(delta)}{' '}
              <span className="text-xs font-sans font-medium">
                {delta === 0 ? 'đ · Khớp 100%' : delta > 0 ? 'đ · Vượt quỹ' : 'đ · Còn dư'}
              </span>
            </div>
          </div>

          <div>
            <div className="text-xs text-slate-500">BHXH DN + Thuế TNCN cả năm</div>
            <div className="mt-1 flex flex-wrap items-baseline gap-x-3 gap-y-0.5 font-mono text-xs tabular-nums text-slate-700">
              <span>BH DN: <strong className="text-slate-900">{formatVnd(result.grandTotals.tong_bh_dn)}</strong> đ</span>
              <span>TNCN: <strong className="text-slate-900">{formatVnd(result.grandTotals.tong_thue_tncn)}</strong> đ</span>
            </div>
            <div className="mt-0.5 font-mono text-xs tabular-nums text-slate-500">
              Thực lĩnh năm: {formatVnd(result.grandTotals.tong_thuc_linh)} đ
            </div>
          </div>
        </div>
      </div>

      {/* Thông báo thao tác */}
      {notice && (
        <div
          className={`rounded-md border px-4 py-2.5 text-xs font-medium ${
            notice.type === 'ok'
              ? 'border-emerald-200 bg-emerald-50 text-emerald-800'
              : notice.type === 'warn'
                ? 'border-amber-200 bg-amber-50 text-amber-800'
                : 'border-red-200 bg-red-50 text-red-800'
          }`}
        >
          {notice.text}
        </div>
      )}

      {/* Thanh 4 bước làm việc */}
      <div className="border-b border-slate-200 bg-white rounded-t-lg px-2 pt-2">
        <div className="flex flex-wrap gap-1">
          {[
            { key: 'setup' as PayrollSubTab, label: '1. Thiết lập quỹ lương & Nhân sự', icon: Users },
            { key: 'timesheet' as PayrollSubTab, label: '2. Bảng chấm công (T1–T12)', icon: CalendarDays },
            {
              key: 'payroll' as PayrollSubTab,
              label: `3. Bảng lương & Thuế TNCN (${config.co_thang_13 ? 'T1–T13' : 'T1–T12'})`,
              icon: Calculator,
            },
            { key: 'summary' as PayrollSubTab, label: '4. Tổng hợp năm & Xuất hồ sơ', icon: FileSpreadsheet },
          ].map((tab) => {
            const Icon = tab.icon;
            const active = subTab === tab.key;
            return (
              <button
                key={tab.key}
                type="button"
                onClick={() => setSubTab(tab.key)}
                className={`inline-flex items-center gap-2 border-b-2 px-4 py-2.5 text-xs font-semibold transition-colors whitespace-nowrap cursor-pointer ${
                  active
                    ? 'border-[#1E3A5F] text-[#1E3A5F]'
                    : 'border-transparent text-slate-500 hover:text-slate-800'
                }`}
              >
                <Icon className="h-3.5 w-3.5" />
                {tab.label}
              </button>
            );
          })}
        </div>
      </div>

      {/* ============================================================
          TAB 1: THIẾT LẬP QUỸ LƯƠNG & DANH SÁCH NHÂN SỰ
         ============================================================ */}
      {subTab === 'setup' && (
        <div className="space-y-5">
          {/* Khối thông số ngân sách & lịch năm */}
          <div className="rounded-lg border border-slate-200 bg-white p-5 space-y-4">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <h2 className="font-display text-sm font-bold text-slate-900">
                Thông số quỹ lương năm &amp; chính sách chấm công
              </h2>
              <button
                type="button"
                onClick={() => setShowStatutorySettings((v) => !v)}
                className="inline-flex items-center gap-1.5 text-xs font-medium text-[#1E3A5F] hover:underline cursor-pointer"
              >
                <Settings2 className="h-3.5 w-3.5" />
                Tham số BHXH / Thuế TNCN
                {showStatutorySettings ? <ChevronUp className="h-3.5 w-3.5" /> : <ChevronDown className="h-3.5 w-3.5" />}
              </button>
            </div>

            <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-4 gap-4">
              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1">
                  Năm tài chính
                </label>
                <select
                  className={INPUT_CLASS}
                  value={config.nam}
                  onChange={(e) => handleYearChange(Number(e.target.value))}
                >
                  {[2024, 2025, 2026, 2027, 2028, 2029, 2030].map((y) => (
                    <option key={y} value={y}>
                      Năm {y}
                    </option>
                  ))}
                </select>
              </div>

              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1">
                  Tổng chi phí lương mục tiêu trong năm (VNĐ)
                </label>
                <input
                  type="number"
                  min={0}
                  step={1000000}
                  className={`${INPUT_CLASS} font-mono tabular-nums`}
                  value={config.tong_chi_phi_muc_tieu}
                  onChange={(e) =>
                    commitConfig({
                      ...config,
                      tong_chi_phi_muc_tieu: Math.max(0, Math.round(Number(e.target.value) || 0)),
                    })
                  }
                />
                <div className="mt-1 font-mono text-[11px] tabular-nums text-slate-500">
                  = {formatVnd(config.tong_chi_phi_muc_tieu)} VNĐ
                </div>
              </div>

              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1">
                  Chỉ tiêu so khớp ngân sách
                </label>
                <select
                  className={INPUT_CLASS}
                  value={config.che_do_muc_tieu}
                  onChange={(e) =>
                    commitConfig({
                      ...config,
                      che_do_muc_tieu: e.target.value as CheDoMucTieuQuyLuong,
                    })
                  }
                >
                  <option value="TONG_CHI_PHI_DN">Tổng chi phí DN (Gross + BHXH DN 21,5%)</option>
                  <option value="TONG_GROSS">Tổng thu nhập gộp (Gross)</option>
                </select>
              </div>

              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1">
                  Lịch làm việc Thứ 7
                </label>
                <select
                  className={INPUT_CLASS}
                  value={config.che_do_thu_7}
                  onChange={(e) =>
                    commitConfig({
                      ...config,
                      che_do_thu_7: e.target.value as CheDoThu7,
                      cham_cong: {},
                    })
                  }
                >
                  <option value="NGHI">Nghỉ Thứ 7 (5 ngày/tuần)</option>
                  <option value="NUA_NGAY">Làm nửa ngày Thứ 7 (5,5 ngày/tuần)</option>
                  <option value="CA_NGAY">Làm cả ngày Thứ 7 (6 ngày/tuần)</option>
                </select>
              </div>
            </div>

            <div className="grid grid-cols-1 md:grid-cols-3 gap-4 pt-2 border-t border-slate-100">
              <div className="flex items-center gap-3">
                <label className="inline-flex items-center gap-2 text-xs font-medium text-slate-800 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={config.co_thang_13}
                    onChange={(e) =>
                      commitConfig({ ...config, co_thang_13: e.target.checked })
                    }
                    className="h-4 w-4 accent-[#1E3A5F]"
                  />
                  Có Lương Tháng 13
                </label>
                {config.co_thang_13 && (
                  <div className="flex items-center gap-1.5 text-xs text-slate-600">
                    <span>Hệ số:</span>
                    <input
                      type="number"
                      min={0}
                      max={3}
                      step={0.1}
                      className="w-16 rounded border border-slate-300 px-2 py-1 text-right font-mono text-xs tabular-nums"
                      value={config.he_so_thang_13}
                      onChange={(e) =>
                        commitConfig({
                          ...config,
                          he_so_thang_13: Math.max(0, Number(e.target.value) || 0),
                        })
                      }
                    />
                    <span>tháng</span>
                  </div>
                )}
              </div>

              <div className="md:col-span-2">
                <div className="flex flex-wrap items-center gap-2 text-xs">
                  <span className="font-medium text-slate-700">
                    Ngày nghỉ lễ / Tết ({config.ngay_nghi_le.length} ngày):
                  </span>
                  <div className="flex flex-wrap items-center gap-1.5">
                    {config.ngay_nghi_le.map((h) => (
                      <span
                        key={h}
                        className="inline-flex items-center gap-1 rounded border border-slate-200 bg-slate-50 px-1.5 py-0.5 font-mono text-[11px] text-slate-700"
                      >
                        {h.split('-').reverse().join('/')}
                        <button
                          type="button"
                          onClick={() => handleRemoveHoliday(h)}
                          className="text-slate-400 hover:text-red-700 cursor-pointer"
                          title="Xóa ngày lễ này"
                        >
                          ×
                        </button>
                      </span>
                    ))}
                  </div>
                  <div className="inline-flex items-center gap-1">
                    <input
                      type="text"
                      placeholder="MM-DD"
                      value={newHolidayInput}
                      onChange={(e) => setNewHolidayInput(e.target.value)}
                      className="w-20 rounded border border-slate-300 px-2 py-0.5 font-mono text-[11px]"
                    />
                    <button
                      type="button"
                      onClick={handleAddHoliday}
                      className="rounded border border-slate-300 bg-white px-2 py-0.5 text-[11px] font-medium text-slate-700 hover:bg-slate-50 cursor-pointer"
                    >
                      + Thêm
                    </button>
                    <button
                      type="button"
                      onClick={() =>
                        commitConfig({
                          ...config,
                          ngay_nghi_le: getDefaultVietnamHolidays(config.nam),
                        })
                      }
                      className="text-[11px] text-[#1E3A5F] hover:underline cursor-pointer ml-1"
                    >
                      Mặc định VN {config.nam}
                    </button>
                  </div>
                </div>
              </div>
            </div>

            {/* Khối tham số BHXH & Thuế TNCN có thể chỉnh sửa */}
            {showStatutorySettings && (
              <div className="mt-3 rounded-md border border-slate-200 bg-slate-50 p-4 space-y-3">
                <div className="flex items-center justify-between">
                  <div className="text-xs font-semibold text-slate-800">
                    Cấu hình tỷ lệ Bảo hiểm bắt buộc &amp; Ngưỡng giảm trừ Thuế TNCN
                  </div>
                  <button
                    type="button"
                    onClick={() =>
                      commitConfig({ ...config, tham_so: { ...DEFAULT_THAM_SO_BH_THUE } })
                    }
                    className="inline-flex items-center gap-1 text-xs font-medium text-[#1E3A5F] hover:underline cursor-pointer"
                  >
                    <RotateCcw className="h-3 w-3" />
                    Khôi phục mặc định
                  </button>
                </div>

                <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-6 gap-3 text-xs">
                  <div>
                    <label className="block text-slate-600 mb-1">BHXH NLĐ (%)</label>
                    <input
                      type="number"
                      step={0.5}
                      className={`${INPUT_CLASS} font-mono tabular-nums`}
                      value={config.tham_so.bhxh_nld}
                      onChange={(e) => updateParam('bhxh_nld', Number(e.target.value))}
                    />
                  </div>
                  <div>
                    <label className="block text-slate-600 mb-1">BHYT NLĐ (%)</label>
                    <input
                      type="number"
                      step={0.5}
                      className={`${INPUT_CLASS} font-mono tabular-nums`}
                      value={config.tham_so.bhyt_nld}
                      onChange={(e) => updateParam('bhyt_nld', Number(e.target.value))}
                    />
                  </div>
                  <div>
                    <label className="block text-slate-600 mb-1">BHTN NLĐ (%)</label>
                    <input
                      type="number"
                      step={0.5}
                      className={`${INPUT_CLASS} font-mono tabular-nums`}
                      value={config.tham_so.bhtn_nld}
                      onChange={(e) => updateParam('bhtn_nld', Number(e.target.value))}
                    />
                  </div>
                  <div>
                    <label className="block text-slate-600 mb-1">BHXH DN (%)</label>
                    <input
                      type="number"
                      step={0.5}
                      className={`${INPUT_CLASS} font-mono tabular-nums`}
                      value={config.tham_so.bhxh_dn}
                      onChange={(e) => updateParam('bhxh_dn', Number(e.target.value))}
                    />
                  </div>
                  <div>
                    <label className="block text-slate-600 mb-1">BHYT DN (%)</label>
                    <input
                      type="number"
                      step={0.5}
                      className={`${INPUT_CLASS} font-mono tabular-nums`}
                      value={config.tham_so.bhyt_dn}
                      onChange={(e) => updateParam('bhyt_dn', Number(e.target.value))}
                    />
                  </div>
                  <div>
                    <label className="block text-slate-600 mb-1">BHTN DN (%)</label>
                    <input
                      type="number"
                      step={0.5}
                      className={`${INPUT_CLASS} font-mono tabular-nums`}
                      value={config.tham_so.bhtn_dn}
                      onChange={(e) => updateParam('bhtn_dn', Number(e.target.value))}
                    />
                  </div>
                </div>

                <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-5 gap-3 text-xs">
                  <div>
                    <label className="block text-slate-600 mb-1">Trần đóng BHXH/BHYT</label>
                    <input
                      type="number"
                      step={100000}
                      className={`${INPUT_CLASS} font-mono tabular-nums`}
                      value={config.tham_so.tran_dong_bhxh_bhyt}
                      onChange={(e) => updateParam('tran_dong_bhxh_bhyt', Number(e.target.value))}
                    />
                  </div>
                  <div>
                    <label className="block text-slate-600 mb-1">Trần đóng BHTN</label>
                    <input
                      type="number"
                      step={100000}
                      className={`${INPUT_CLASS} font-mono tabular-nums`}
                      value={config.tham_so.tran_dong_bhtn}
                      onChange={(e) => updateParam('tran_dong_bhtn', Number(e.target.value))}
                    />
                  </div>
                  <div>
                    <label className="block text-slate-600 mb-1">Giảm trừ bản thân</label>
                    <input
                      type="number"
                      step={500000}
                      className={`${INPUT_CLASS} font-mono tabular-nums`}
                      value={config.tham_so.giam_tru_ban_than}
                      onChange={(e) => updateParam('giam_tru_ban_than', Number(e.target.value))}
                    />
                  </div>
                  <div>
                    <label className="block text-slate-600 mb-1">Giảm trừ người phụ thuộc</label>
                    <input
                      type="number"
                      step={200000}
                      className={`${INPUT_CLASS} font-mono tabular-nums`}
                      value={config.tham_so.giam_tru_nguoi_phu_thuoc}
                      onChange={(e) =>
                        updateParam('giam_tru_nguoi_phu_thuoc', Number(e.target.value))
                      }
                    />
                  </div>
                  <div>
                    <label className="block text-slate-600 mb-1">Trần ăn trưa miễn thuế</label>
                    <input
                      type="number"
                      step={10000}
                      className={`${INPUT_CLASS} font-mono tabular-nums`}
                      value={config.tham_so.tran_an_trua_mien_thue}
                      onChange={(e) => updateParam('tran_an_trua_mien_thue', Number(e.target.value))}
                    />
                  </div>
                </div>
              </div>
            )}
          </div>

          {/* Danh sách nhân sự */}
          <div className="rounded-lg border border-slate-200 bg-white">
            <div className="flex flex-wrap items-center justify-between gap-3 border-b border-slate-200 px-5 py-3.5">
              <div>
                <h2 className="font-display text-sm font-bold text-slate-900">
                  Danh sách nhân sự ({config.nhan_su.length})
                </h2>
                <p className="text-xs text-slate-500 mt-0.5">
                  Bật/tắt BHXH và chế độ thuế TNCN riêng cho từng người. Sau khi điều chỉnh hệ số chức danh, bấm &ldquo;Tự phân bổ từ quỹ năm&rdquo;.
                </p>
              </div>
              <div className="flex flex-wrap items-center gap-2">
                <button
                  type="button"
                  onClick={handleSuggestFromDossier}
                  className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 cursor-pointer"
                >
                  <UserPlus className="h-3.5 w-3.5 text-[#1E3A5F]" />
                  Gợi ý từ hồ sơ DN
                </button>
                <button
                  type="button"
                  onClick={downloadPayrollEmployeeTemplate}
                  className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 cursor-pointer"
                >
                  <Download className="h-3.5 w-3.5" />
                  Tải mẫu Excel
                </button>
                <button
                  type="button"
                  onClick={() => excelInputRef.current?.click()}
                  className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 cursor-pointer"
                >
                  <Upload className="h-3.5 w-3.5" />
                  Nhập Excel
                </button>
                <input
                  ref={excelInputRef}
                  type="file"
                  accept=".xlsx,.xls"
                  onChange={handleImportExcelFile}
                  className="hidden"
                />
                <button
                  type="button"
                  onClick={handleAddEmployee}
                  className="inline-flex items-center gap-1.5 rounded-md bg-[#1E3A5F] px-3 py-1.5 text-xs font-medium text-white hover:bg-[#162C49] cursor-pointer"
                >
                  <Plus className="h-3.5 w-3.5" />
                  Thêm nhân sự
                </button>
              </div>
            </div>

            {config.nhan_su.length === 0 ? (
              <div className="px-5 py-10 text-center text-xs text-slate-500">
                Chưa có nhân sự nào. Bấm <strong>Gợi ý từ hồ sơ DN</strong>, <strong>Nhập Excel</strong> hoặc <strong>Thêm nhân sự</strong> để bắt đầu.
              </div>
            ) : (
              <div className="overflow-x-auto">
                <table className="w-full text-left border-collapse text-xs">
                  <thead>
                    <tr className="border-b border-slate-200 bg-slate-50 text-[11px] font-semibold text-slate-600">
                      <th className="px-3 py-2.5 whitespace-nowrap">Mã / Họ và tên</th>
                      <th className="px-2.5 py-2.5 whitespace-nowrap">CCCD / MST</th>
                      <th className="px-2.5 py-2.5 whitespace-nowrap">Chức danh / Phòng ban</th>
                      <th className="px-2 py-2.5 text-right whitespace-nowrap">Hệ số</th>
                      <th className="px-2 py-2.5 text-center whitespace-nowrap">Tháng làm</th>
                      <th className="px-2 py-2.5 text-center whitespace-nowrap">BHXH</th>
                      <th className="px-2 py-2.5 whitespace-nowrap">Thuế TNCN / NPT</th>
                      <th className="px-2 py-2.5 text-right whitespace-nowrap">Lương cơ bản</th>
                      <th className="px-2 py-2.5 text-right whitespace-nowrap">PC Ăn trưa</th>
                      <th className="px-2 py-2.5 text-right whitespace-nowrap">PC ĐT / TP / Xăng</th>
                      <th className="px-2 py-2.5 text-center whitespace-nowrap">Xóa</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-200">
                    {config.nhan_su.map((emp) => (
                      <tr key={emp.id} className="hover:bg-slate-50/70 align-top">
                        <td className="px-3 py-2.5 space-y-1 min-w-[180px]">
                          <input
                            type="text"
                            placeholder="Họ và tên"
                            className="w-full rounded border border-slate-300 px-2 py-1 text-xs font-medium text-slate-900 focus:border-[#1E3A5F] focus:outline-none"
                            value={emp.ho_ten}
                            onChange={(e) => handleUpdateEmployee(emp.id, { ho_ten: e.target.value })}
                          />
                          <input
                            type="text"
                            placeholder="Mã NV"
                            className="w-24 rounded border border-slate-200 bg-slate-50 px-2 py-0.5 font-mono text-[11px] text-slate-700 focus:border-[#1E3A5F] focus:bg-white focus:outline-none"
                            value={emp.ma_nv}
                            onChange={(e) => handleUpdateEmployee(emp.id, { ma_nv: e.target.value })}
                          />
                        </td>

                        <td className="px-2.5 py-2.5 space-y-1 min-w-[140px]">
                          <input
                            type="text"
                            placeholder="Số CCCD 12 số"
                            className="w-full rounded border border-slate-300 px-2 py-1 font-mono text-[11px] tabular-nums focus:border-[#1E3A5F] focus:outline-none"
                            value={emp.so_cccd}
                            onChange={(e) => handleUpdateEmployee(emp.id, { so_cccd: e.target.value })}
                          />
                          <input
                            type="text"
                            placeholder="MST cá nhân"
                            className="w-full rounded border border-slate-200 bg-slate-50 px-2 py-0.5 font-mono text-[11px] tabular-nums focus:border-[#1E3A5F] focus:bg-white focus:outline-none"
                            value={emp.ma_so_thue}
                            onChange={(e) => handleUpdateEmployee(emp.id, { ma_so_thue: e.target.value })}
                          />
                        </td>

                        <td className="px-2.5 py-2.5 space-y-1 min-w-[155px]">
                          <input
                            type="text"
                            placeholder="Chức danh"
                            className="w-full rounded border border-slate-300 px-2 py-1 text-xs focus:border-[#1E3A5F] focus:outline-none"
                            value={emp.chuc_danh}
                            onChange={(e) => {
                              const title = e.target.value;
                              handleUpdateEmployee(emp.id, {
                                chuc_danh: title,
                                he_so_chuc_danh: suggestRoleCoefficient(title),
                              });
                            }}
                          />
                          <input
                            type="text"
                            placeholder="Phòng ban"
                            className="w-full rounded border border-slate-200 bg-slate-50 px-2 py-0.5 text-[11px] text-slate-600 focus:border-[#1E3A5F] focus:bg-white focus:outline-none"
                            value={emp.phong_ban}
                            onChange={(e) => handleUpdateEmployee(emp.id, { phong_ban: e.target.value })}
                          />
                        </td>

                        <td className="px-2 py-2.5 text-right">
                          <input
                            type="number"
                            min={0.2}
                            max={10}
                            step={0.1}
                            className="w-16 rounded border border-slate-300 px-2 py-1 text-right font-mono text-xs tabular-nums focus:border-[#1E3A5F] focus:outline-none"
                            value={emp.he_so_chuc_danh}
                            onChange={(e) =>
                              handleUpdateEmployee(emp.id, {
                                he_so_chuc_danh: Math.max(0.2, Number(e.target.value) || 1),
                              })
                            }
                          />
                        </td>

                        <td className="px-2 py-2.5 whitespace-nowrap">
                          <div className="flex items-center gap-1 justify-center">
                            <select
                              className="rounded border border-slate-300 px-1 py-1 font-mono text-[11px]"
                              value={emp.tu_thang}
                              onChange={(e) =>
                                handleUpdateEmployee(emp.id, { tu_thang: Number(e.target.value) })
                              }
                            >
                              {Array.from({ length: 12 }, (_, i) => i + 1).map((m) => (
                                <option key={m} value={m}>T{m}</option>
                              ))}
                            </select>
                            <span className="text-slate-400">–</span>
                            <select
                              className="rounded border border-slate-300 px-1 py-1 font-mono text-[11px]"
                              value={emp.den_thang}
                              onChange={(e) =>
                                handleUpdateEmployee(emp.id, { den_thang: Number(e.target.value) })
                              }
                            >
                              {Array.from({ length: 12 }, (_, i) => i + 1).map((m) => (
                                <option key={m} value={m}>T{m}</option>
                              ))}
                            </select>
                          </div>
                        </td>

                        <td className="px-2 py-2.5 text-center">
                          <label className="inline-flex flex-col items-center gap-1 cursor-pointer">
                            <input
                              type="checkbox"
                              checked={emp.dong_bhxh}
                              onChange={(e) =>
                                handleUpdateEmployee(emp.id, { dong_bhxh: e.target.checked })
                              }
                              className="h-4 w-4 accent-[#1E3A5F]"
                            />
                            <span className={`text-[10px] font-medium ${emp.dong_bhxh ? 'text-[#1E3A5F]' : 'text-slate-400'}`}>
                              {emp.dong_bhxh ? 'Có' : 'Không'}
                            </span>
                          </label>
                        </td>

                        <td className="px-2 py-2.5 space-y-1 min-w-[125px]">
                          <select
                            className="w-full rounded border border-slate-300 px-1.5 py-1 text-[11px]"
                            value={emp.che_do_thue}
                            onChange={(e) =>
                              handleUpdateEmployee(emp.id, {
                                che_do_thue: e.target.value as CheDoThueTNCN,
                              })
                            }
                          >
                            <option value="LUY_TIEN">Lũy tiến 7 bậc</option>
                            <option value="KHAU_TRU_10">Khấu trừ 10%</option>
                            <option value="KHONG_KHAU_TRU">Không khấu trừ</option>
                          </select>
                          {emp.che_do_thue === 'LUY_TIEN' && (
                            <div className="flex items-center justify-between gap-1 text-[11px] text-slate-600">
                              <span>NPT:</span>
                              <input
                                type="number"
                                min={0}
                                max={15}
                                className="w-14 rounded border border-slate-200 px-1.5 py-0.5 text-right font-mono text-[11px] tabular-nums"
                                value={emp.so_nguoi_phu_thuoc}
                                onChange={(e) =>
                                  handleUpdateEmployee(emp.id, {
                                    so_nguoi_phu_thuoc: Math.max(0, Math.round(Number(e.target.value) || 0)),
                                  })
                                }
                              />
                            </div>
                          )}
                        </td>

                        <td className="px-2 py-2.5 text-right">
                          <input
                            type="number"
                            min={0}
                            step={100000}
                            className={`${COMPACT_NUM_INPUT} w-28`}
                            value={emp.luong_co_ban}
                            onChange={(e) =>
                              handleUpdateEmployee(emp.id, {
                                luong_co_ban: Math.max(0, Math.round(Number(e.target.value) || 0)),
                              })
                            }
                          />
                        </td>

                        <td className="px-2 py-2.5 text-right">
                          <input
                            type="number"
                            min={0}
                            step={50000}
                            className={COMPACT_NUM_INPUT}
                            value={emp.pc_an_trua}
                            onChange={(e) =>
                              handleUpdateEmployee(emp.id, {
                                pc_an_trua: Math.max(0, Math.round(Number(e.target.value) || 0)),
                              })
                            }
                          />
                        </td>

                        <td className="px-2 py-2.5 space-y-1 min-w-[165px]">
                          <div className="flex items-center justify-between gap-1 text-[11px] text-slate-500">
                            <span>ĐT:</span>
                            <input
                              type="number"
                              min={0}
                              step={50000}
                              className="w-24 rounded border border-slate-200 px-1.5 py-0.5 text-right font-mono text-[11px] tabular-nums text-slate-900"
                              value={emp.pc_dien_thoai}
                              onChange={(e) =>
                                handleUpdateEmployee(emp.id, {
                                  pc_dien_thoai: Math.max(0, Math.round(Number(e.target.value) || 0)),
                                })
                              }
                            />
                          </div>
                          <div className="flex items-center justify-between gap-1 text-[11px] text-slate-500">
                            <span>TP:</span>
                            <input
                              type="number"
                              min={0}
                              step={50000}
                              className="w-24 rounded border border-slate-200 px-1.5 py-0.5 text-right font-mono text-[11px] tabular-nums text-slate-900"
                              value={emp.pc_trang_phuc}
                              onChange={(e) =>
                                handleUpdateEmployee(emp.id, {
                                  pc_trang_phuc: Math.max(0, Math.round(Number(e.target.value) || 0)),
                                })
                              }
                            />
                          </div>
                          <div className="flex items-center justify-between gap-1 text-[11px] text-slate-500">
                            <span>Xăng:</span>
                            <input
                              type="number"
                              min={0}
                              step={50000}
                              className="w-24 rounded border border-slate-200 px-1.5 py-0.5 text-right font-mono text-[11px] tabular-nums text-slate-900"
                              value={emp.pc_xang_xe}
                              onChange={(e) =>
                                handleUpdateEmployee(emp.id, {
                                  pc_xang_xe: Math.max(0, Math.round(Number(e.target.value) || 0)),
                                })
                              }
                            />
                          </div>
                        </td>

                        <td className="px-2 py-2.5 text-center">
                          <button
                            type="button"
                            onClick={() => handleDeleteEmployee(emp.id)}
                            title="Xóa nhân sự"
                            className="p-1 text-slate-400 hover:text-red-700 cursor-pointer"
                          >
                            <Trash2 className="h-3.5 w-3.5" />
                          </button>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            )}
          </div>
        </div>
      )}

      {/* ============================================================
          TAB 2: BẢNG CHẤM CÔNG 12 THÁNG
         ============================================================ */}
      {subTab === 'timesheet' && (
        <div className="space-y-4">
          {/* Thanh chọn Tháng 1..12 */}
          <div className="rounded-lg border border-slate-200 bg-white p-4 space-y-3">
            <div className="flex flex-wrap items-center justify-between gap-3">
              <div className="flex flex-wrap items-center gap-1.5">
                {Array.from({ length: 12 }, (_, i) => i + 1).map((m) => {
                  const active = tsMonth === m;
                  return (
                    <button
                      key={m}
                      type="button"
                      onClick={() => setSelectedMonth(m)}
                      className={`rounded-md border px-2.5 py-1.5 font-mono text-xs font-semibold transition-colors cursor-pointer ${
                        active
                          ? 'border-[#1E3A5F] bg-[#1E3A5F] text-white'
                          : 'border-slate-200 bg-white text-slate-700 hover:bg-slate-50'
                      }`}
                    >
                      T{String(m).padStart(2, '0')}
                    </button>
                  );
                })}
              </div>

              <div className="flex flex-wrap items-center gap-2">
                <button
                  type="button"
                  onClick={() => handleResetMonthTimesheet(tsMonth)}
                  className="inline-flex items-center gap-1 rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 cursor-pointer"
                >
                  <RotateCcw className="h-3.5 w-3.5" />
                  Đặt lại T{String(tsMonth).padStart(2, '0')}
                </button>
                <button
                  type="button"
                  onClick={handleResetAllYearTimesheet}
                  className="inline-flex items-center gap-1 rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 cursor-pointer"
                >
                  Đặt lại cả năm
                </button>
                <button
                  type="button"
                  onClick={() =>
                    exportPayrollWorkbookToExcel(dossier, config, result, {
                      mode: 'SINGLE_MONTH',
                      month: tsMonth,
                    })
                  }
                  className="inline-flex items-center gap-1 rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 cursor-pointer"
                >
                  <FileSpreadsheet className="h-3.5 w-3.5 text-emerald-700" />
                  Excel T{String(tsMonth).padStart(2, '0')}
                </button>
                <button
                  type="button"
                  onClick={() => setPrintMode({ type: 'TIMESHEET', month: tsMonth })}
                  className="inline-flex items-center gap-1 rounded-md bg-[#1E3A5F] px-3 py-1.5 text-xs font-medium text-white hover:bg-[#162C49] cursor-pointer"
                >
                  <Printer className="h-3.5 w-3.5" />
                  In / PDF A4 ngang
                </button>
              </div>
            </div>

            <div className="flex flex-wrap items-center justify-between gap-2 text-xs text-slate-500 border-t border-slate-100 pt-2.5">
              <div>
                <strong className="text-slate-800">
                  Tháng {String(tsMonth).padStart(2, '0')}/{config.nam}
                </strong>{' '}
                · Công chuẩn:{' '}
                <strong className="font-mono tabular-nums text-[#1E3A5F]">
                  {tsMonthData.cong_chuan}
                </strong>{' '}
                ngày
              </div>
              <div>
                Bấm trực tiếp vào ô ngày để chuyển ký hiệu:{' '}
                <span className="font-mono text-slate-800">X</span> (1 công) ·{' '}
                <span className="font-mono text-slate-800">X/2</span> (0,5 công) ·{' '}
                <span className="font-mono text-emerald-700">L</span> (Nghỉ lễ) ·{' '}
                <span className="font-mono text-[#1E3A5F]">P</span> (Nghỉ phép) ·{' '}
                <span className="font-mono text-red-700">KL</span> (Không lương)
              </div>
            </div>
          </div>

          {/* Lưới chấm công 31 ngày */}
          <div className="rounded-lg border border-slate-200 bg-white overflow-x-auto">
            <table className="w-full border-collapse text-xs">
              <thead>
                <tr className="border-b border-slate-200 bg-slate-50 text-[11px] text-slate-600">
                  <th className="sticky left-0 z-10 bg-slate-50 border-r border-slate-200 px-3 py-2 text-left min-w-[175px]">
                    Nhân sự
                  </th>
                  {Array.from({ length: tsDays }, (_, i) => i + 1).map((d) => {
                    const dow = getDayOfWeek(config.nam, tsMonth, d);
                    const isSun = dow === 0;
                    const isSat = dow === 6;
                    return (
                      <th
                        key={d}
                        className={`border-r border-slate-200 px-1 py-1.5 text-center font-mono min-w-[30px] ${
                          isSun ? 'bg-red-50/70 text-red-700' : isSat ? 'bg-slate-100 text-slate-600' : ''
                        }`}
                      >
                        <div>{d}</div>
                        <div className="text-[10px] font-sans font-normal">
                          {getWeekdayShortLabel(dow)}
                        </div>
                      </th>
                    );
                  })}
                  <th className="px-2 py-2 text-right font-semibold whitespace-nowrap">Làm</th>
                  <th className="px-2 py-2 text-right font-semibold whitespace-nowrap">Lễ</th>
                  <th className="px-2 py-2 text-right font-semibold whitespace-nowrap">Phép</th>
                  <th className="px-2 py-2 text-right font-semibold whitespace-nowrap">KL</th>
                  <th className="sticky right-0 z-10 bg-slate-50 border-l border-slate-200 px-2.5 py-2 text-right font-bold text-[#1E3A5F] whitespace-nowrap">
                    Tổng công
                  </th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-200">
                {config.nhan_su.map((emp) => {
                  const summary = tsMap[emp.id];
                  const active = summary?.active ?? false;
                  return (
                    <tr key={emp.id} className={active ? 'hover:bg-slate-50/50' : 'bg-slate-50/80 text-slate-400'}>
                      <td className="sticky left-0 z-10 bg-white border-r border-slate-200 px-3 py-2">
                        <div className="flex items-center justify-between gap-2">
                          <div className="min-w-0">
                            <div className="font-medium text-slate-900 truncate max-w-[140px]">
                              {emp.ho_ten || '(Chưa nhập tên)'}
                            </div>
                            <div className="text-[10px] text-slate-500 truncate">
                              {emp.ma_nv} · {emp.chuc_danh}
                            </div>
                          </div>
                          {active && (
                            <button
                              type="button"
                              onClick={() => handleResetTimesheetRow(tsMonth, emp)}
                              title="Đặt lại công chuẩn dòng này"
                              className="text-slate-400 hover:text-[#1E3A5F] cursor-pointer shrink-0"
                            >
                              <RotateCcw className="h-3 w-3" />
                            </button>
                          )}
                        </div>
                      </td>

                      {Array.from({ length: tsDays }, (_, i) => {
                        const code = summary?.codes[i] || '';
                        const cellColor =
                          code === 'L'
                            ? 'bg-emerald-50 text-emerald-800 font-semibold'
                            : code === 'P'
                              ? 'bg-blue-50 text-[#1E3A5F] font-semibold'
                              : code === 'KL'
                                ? 'bg-red-50 text-red-700 font-semibold'
                                : code === 'CN' || code === 'T7'
                                  ? 'bg-slate-100 text-slate-400'
                                  : code === 'N'
                                    ? 'bg-amber-50 text-amber-800 font-medium'
                                    : 'text-slate-800';
                        return (
                          <td key={i} className="border-r border-slate-200 p-0 text-center">
                            <button
                              type="button"
                              disabled={!active}
                              onClick={() => handleToggleTimesheetCell(tsMonth, emp.id, i)}
                              className={`w-full h-9 font-mono text-[11px] transition-colors ${cellColor} ${
                                active ? 'hover:bg-slate-200/70 cursor-pointer' : 'cursor-not-allowed'
                              }`}
                            >
                              {displayChamCongCode(code)}
                            </button>
                          </td>
                        );
                      })}

                      <td className="px-2 py-2 text-right font-mono tabular-nums">
                        {summary?.cong_di_lam ?? 0}
                      </td>
                      <td className="px-2 py-2 text-right font-mono tabular-nums">
                        {summary?.cong_le ?? 0}
                      </td>
                      <td className="px-2 py-2 text-right font-mono tabular-nums">
                        {summary?.cong_phep ?? 0}
                      </td>
                      <td className="px-2 py-2 text-right font-mono tabular-nums text-red-700">
                        {summary?.nghi_khong_luong ?? 0}
                      </td>
                      <td className="sticky right-0 z-10 bg-white border-l border-slate-200 px-2.5 py-2 text-right font-mono font-bold tabular-nums text-[#1E3A5F]">
                        {summary?.tong_cong_huong_luong ?? 0}
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        </div>
      )}

      {/* ============================================================
          TAB 3: BẢNG LƯƠNG & THUẾ TNCN (THÁNG 1–12 & THÁNG 13)
         ============================================================ */}
      {subTab === 'payroll' && (
        <div className="space-y-4">
          <div className="rounded-lg border border-slate-200 bg-white p-4 space-y-3">
            <div className="flex flex-wrap items-center justify-between gap-3">
              <div className="flex flex-wrap items-center gap-1.5">
                {Array.from({ length: 12 }, (_, i) => i + 1).map((m) => (
                  <button
                    key={m}
                    type="button"
                    onClick={() => setSelectedMonth(m)}
                    className={`rounded-md border px-2.5 py-1.5 font-mono text-xs font-semibold transition-colors cursor-pointer ${
                      activePayrollMonth.month === m
                        ? 'border-[#1E3A5F] bg-[#1E3A5F] text-white'
                        : 'border-slate-200 bg-white text-slate-700 hover:bg-slate-50'
                    }`}
                  >
                    T{String(m).padStart(2, '0')}
                  </button>
                ))}
                {config.co_thang_13 && (
                  <button
                    type="button"
                    onClick={() => setSelectedMonth(13)}
                    className={`rounded-md border px-3 py-1.5 font-mono text-xs font-semibold transition-colors cursor-pointer ${
                      activePayrollMonth.month === 13
                        ? 'border-[#1E3A5F] bg-[#1E3A5F] text-white'
                        : 'border-slate-300 bg-slate-50 text-[#1E3A5F] hover:bg-slate-100'
                    }`}
                  >
                    Tháng 13
                  </button>
                )}
              </div>

              <div className="flex flex-wrap items-center gap-2">
                <button
                  type="button"
                  onClick={() =>
                    exportPayrollWorkbookToExcel(dossier, config, result, {
                      mode: 'SINGLE_MONTH',
                      month: activePayrollMonth.month,
                    })
                  }
                  className="inline-flex items-center gap-1 rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 cursor-pointer"
                >
                  <FileSpreadsheet className="h-3.5 w-3.5 text-emerald-700" />
                  Excel kỳ này
                </button>
                <button
                  type="button"
                  onClick={() => setPrintMode({ type: 'PAYROLL', month: activePayrollMonth.month })}
                  className="inline-flex items-center gap-1 rounded-md bg-[#1E3A5F] px-3 py-1.5 text-xs font-medium text-white hover:bg-[#162C49] cursor-pointer"
                >
                  <Printer className="h-3.5 w-3.5" />
                  In / PDF A4 ngang
                </button>
              </div>
            </div>

            <div className="text-xs text-slate-500 border-t border-slate-100 pt-2.5 flex flex-wrap items-center justify-between gap-2">
              <span>
                <strong className="text-slate-800">{activePayrollMonth.label}</strong> — Gõ sửa trực tiếp vào các ô lương, phụ cấp hoặc thưởng/điều chỉnh; hệ thống tự tính lại BHXH, Thuế TNCN, Thực lĩnh và Tổng quỹ năm ngay lập tức.
              </span>
              <span className="font-mono tabular-nums text-slate-700">
                Tổng CP DN kỳ này: <strong className="text-[#1E3A5F]">{formatVnd(activePayrollMonth.totals.tong_chi_phi_dn)} đ</strong>
              </span>
            </div>
          </div>

          {/* Bảng lương chi tiết có chỉnh tay từng ô */}
          <div className="rounded-lg border border-slate-200 bg-white overflow-x-auto">
            <table className="w-full border-collapse text-xs">
              <thead>
                <tr className="border-b border-slate-200 bg-slate-50 text-[11px] font-semibold text-slate-600">
                  <th className="sticky left-0 z-10 bg-slate-50 border-r border-slate-200 px-3 py-2.5 text-left min-w-[170px]">
                    Nhân sự
                  </th>
                  <th className="px-2 py-2.5 text-right whitespace-nowrap">
                    {activePayrollMonth.month === 13 ? 'Tháng' : 'Công'}
                  </th>
                  <th className="px-2 py-2.5 text-right whitespace-nowrap">
                    {activePayrollMonth.month === 13 ? 'Lương T13' : 'Lương cơ bản'}
                  </th>
                  {activePayrollMonth.month !== 13 && (
                    <>
                      <th className="px-2 py-2.5 text-right whitespace-nowrap">Lương công</th>
                      <th className="px-2 py-2.5 text-right whitespace-nowrap">PC Ăn trưa</th>
                      <th className="px-2 py-2.5 text-right whitespace-nowrap">PC ĐT + TP + Xăng</th>
                    </>
                  )}
                  <th className="px-2 py-2.5 text-right whitespace-nowrap">Thưởng / ĐC</th>
                  <th className="px-2 py-2.5 text-right whitespace-nowrap text-slate-900">Tổng Gross</th>
                  {activePayrollMonth.month !== 13 && (
                    <th className="px-2 py-2.5 text-right whitespace-nowrap">BHXH NLĐ</th>
                  )}
                  <th className="px-2 py-2.5 text-right whitespace-nowrap">Giảm trừ</th>
                  <th className="px-2 py-2.5 text-right whitespace-nowrap">Thuế TNCN</th>
                  <th className="px-2 py-2.5 text-right whitespace-nowrap text-emerald-800">Thực lĩnh</th>
                  {activePayrollMonth.month !== 13 && (
                    <th className="px-2 py-2.5 text-right whitespace-nowrap">BHXH DN</th>
                  )}
                  <th className="px-2.5 py-2.5 text-right whitespace-nowrap text-[#1E3A5F]">Tổng CP DN</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-200">
                {activePayrollMonth.rows.map((row) => {
                  const isM13 = row.month === 13;
                  return (
                    <tr
                      key={row.emp.id}
                      className={
                        !row.active
                          ? 'bg-slate-50/70 text-slate-400'
                          : row.hasOverride
                            ? 'bg-amber-50/30'
                            : 'hover:bg-slate-50/60'
                      }
                    >
                      <td className="sticky left-0 z-10 bg-white border-r border-slate-200 px-3 py-2">
                        <div className="flex items-start justify-between gap-2">
                          <div className="min-w-0">
                            <div className="font-medium text-slate-900 truncate max-w-[140px]">
                              {row.emp.ho_ten || '(Chưa nhập tên)'}
                            </div>
                            <div className="text-[10px] text-slate-500">
                              {row.emp.chuc_danh}
                              {row.hasOverride && (
                                <span className="ml-1.5 text-amber-700 font-medium">· Đã sửa tay</span>
                              )}
                            </div>
                          </div>
                          {row.hasOverride && (
                            <button
                              type="button"
                              onClick={() => handleClearSalaryOverride(row.month, row.emp.id)}
                              title="Hoàn tác về mức chuẩn"
                              className="text-amber-700 hover:text-slate-900 cursor-pointer shrink-0"
                            >
                              <RotateCcw className="h-3.5 w-3.5" />
                            </button>
                          )}
                        </div>
                      </td>

                      <td className="px-2 py-2 text-right font-mono tabular-nums whitespace-nowrap">
                        {row.active ? (
                          isM13 ? (
                            `${row.tong_cong_huong_luong}/12`
                          ) : (
                            `${row.tong_cong_huong_luong}/${row.cong_chuan}`
                          )
                        ) : (
                          '—'
                        )}
                      </td>

                      <td className="px-2 py-2 text-right">
                        {row.active ? (
                          <input
                            type="number"
                            min={0}
                            step={100000}
                            className={`${COMPACT_NUM_INPUT} w-28`}
                            value={row.luong_co_ban}
                            onChange={(e) =>
                              handleUpdateSalaryOverride(
                                row.month,
                                row.emp.id,
                                'luong_co_ban',
                                Math.max(0, Math.round(Number(e.target.value) || 0))
                              )
                            }
                          />
                        ) : (
                          <span className="font-mono">0</span>
                        )}
                      </td>

                      {!isM13 && (
                        <>
                          <td className="px-2 py-2 text-right font-mono tabular-nums">
                            {formatVnd(row.luong_theo_cong)}
                          </td>
                          <td className="px-2 py-2 text-right">
                            {row.active ? (
                              <input
                                type="number"
                                min={0}
                                step={50000}
                                className="w-20 rounded border border-slate-300 px-1.5 py-1 text-right font-mono text-xs tabular-nums"
                                value={row.pc_an_trua}
                                onChange={(e) =>
                                  handleUpdateSalaryOverride(
                                    row.month,
                                    row.emp.id,
                                    'pc_an_trua',
                                    Math.max(0, Math.round(Number(e.target.value) || 0))
                                  )
                                }
                              />
                            ) : (
                              '0'
                            )}
                          </td>
                          <td className="px-2 py-2 text-right font-mono tabular-nums text-slate-600">
                            {formatVnd(row.pc_dien_thoai + row.pc_trang_phuc + row.pc_xang_xe + row.pc_khac_chiu_thue)}
                          </td>
                        </>
                      )}

                      <td className="px-2 py-2 text-right">
                        {row.active ? (
                          <input
                            type="number"
                            step={50000}
                            className="w-24 rounded border border-slate-300 px-1.5 py-1 text-right font-mono text-xs tabular-nums"
                            value={row.thuong_them}
                            onChange={(e) =>
                              handleUpdateSalaryOverride(
                                row.month,
                                row.emp.id,
                                'thuong_them',
                                Math.round(Number(e.target.value) || 0)
                              )
                            }
                          />
                        ) : (
                          '0'
                        )}
                      </td>

                      <td className="px-2 py-2 text-right font-mono font-semibold tabular-nums text-slate-900">
                        {formatVnd(row.tong_thu_nhap)}
                      </td>

                      {!isM13 && (
                        <td
                          className="px-2 py-2 text-right font-mono tabular-nums text-slate-700"
                          title={`BHXH: ${formatVnd(row.bhxh_nld)} · BHYT: ${formatVnd(row.bhyt_nld)} · BHTN: ${formatVnd(row.bhtn_nld)}`}
                        >
                          {formatVnd(row.tong_bh_nld)}
                        </td>
                      )}

                      <td className="px-2 py-2 text-right font-mono tabular-nums text-slate-500">
                        {formatVnd(row.giam_tru_gia_canh)}
                      </td>

                      <td className="px-2 py-2 text-right font-mono tabular-nums text-amber-800">
                        {formatVnd(row.thue_tncn)}
                      </td>

                      <td className="px-2 py-2 text-right font-mono font-semibold tabular-nums text-emerald-800">
                        {formatVnd(row.thuc_linh)}
                      </td>

                      {!isM13 && (
                        <td
                          className="px-2 py-2 text-right font-mono tabular-nums text-slate-700"
                          title={`BHXH DN: ${formatVnd(row.bhxh_dn)} · BHYT DN: ${formatVnd(row.bhyt_dn)} · BHTN DN: ${formatVnd(row.bhtn_dn)}`}
                        >
                          {formatVnd(row.tong_bh_dn)}
                        </td>
                      )}

                      <td className="px-2.5 py-2 text-right font-mono font-bold tabular-nums text-[#1E3A5F]">
                        {formatVnd(row.tong_chi_phi_dn)}
                      </td>
                    </tr>
                  );
                })}
              </tbody>
              <tfoot>
                <tr className="border-t-2 border-slate-300 bg-slate-50 font-bold text-slate-900">
                  <td className="sticky left-0 z-10 bg-slate-50 border-r border-slate-200 px-3 py-2.5 uppercase">
                    Tổng cộng
                  </td>
                  <td className="px-2 py-2.5" />
                  <td className="px-2 py-2.5 text-right font-mono tabular-nums">
                    {formatVnd(activePayrollMonth.totals.luong_co_ban)}
                  </td>
                  {activePayrollMonth.month !== 13 && (
                    <>
                      <td className="px-2 py-2.5 text-right font-mono tabular-nums">
                        {formatVnd(activePayrollMonth.totals.luong_theo_cong)}
                      </td>
                      <td className="px-2 py-2.5 text-right font-mono tabular-nums">
                        {formatVnd(activePayrollMonth.rows.reduce((s, r) => s + r.pc_an_trua, 0))}
                      </td>
                      <td className="px-2 py-2.5 text-right font-mono tabular-nums">
                        {formatVnd(
                          activePayrollMonth.rows.reduce(
                            (s, r) => s + r.pc_dien_thoai + r.pc_trang_phuc + r.pc_xang_xe + r.pc_khac_chiu_thue,
                            0
                          )
                        )}
                      </td>
                    </>
                  )}
                  <td className="px-2 py-2.5 text-right font-mono tabular-nums">
                    {formatVnd(activePayrollMonth.totals.thuong_them)}
                  </td>
                  <td className="px-2 py-2.5 text-right font-mono tabular-nums">
                    {formatVnd(activePayrollMonth.totals.tong_thu_nhap)}
                  </td>
                  {activePayrollMonth.month !== 13 && (
                    <td className="px-2 py-2.5 text-right font-mono tabular-nums">
                      {formatVnd(activePayrollMonth.totals.tong_bh_nld)}
                    </td>
                  )}
                  <td className="px-2 py-2.5 text-right font-mono tabular-nums">
                    {formatVnd(activePayrollMonth.rows.reduce((s, r) => s + r.giam_tru_gia_canh, 0))}
                  </td>
                  <td className="px-2 py-2.5 text-right font-mono tabular-nums text-amber-800">
                    {formatVnd(activePayrollMonth.totals.thue_tncn)}
                  </td>
                  <td className="px-2 py-2.5 text-right font-mono tabular-nums text-emerald-800">
                    {formatVnd(activePayrollMonth.totals.thuc_linh)}
                  </td>
                  {activePayrollMonth.month !== 13 && (
                    <td className="px-2 py-2.5 text-right font-mono tabular-nums">
                      {formatVnd(activePayrollMonth.totals.tong_bh_dn)}
                    </td>
                  )}
                  <td className="px-2.5 py-2.5 text-right font-mono tabular-nums text-[#1E3A5F]">
                    {formatVnd(activePayrollMonth.totals.tong_chi_phi_dn)}
                  </td>
                </tr>
              </tfoot>
            </table>
          </div>
        </div>
      )}

      {/* ============================================================
          TAB 4: TỔNG HỢP NĂM & XUẤT HỒ SƠ (EXCEL CÔNG THỨC + IN PDF)
         ============================================================ */}
      {subTab === 'summary' && (
        <div className="space-y-5">
          {/* Khu vực xuất file & thông tin người ký */}
          <div className="rounded-lg border border-slate-200 bg-white p-5 space-y-4">
            <div className="flex flex-wrap items-center justify-between gap-4">
              <div>
                <h2 className="font-display text-sm font-bold text-slate-900">
                  Xuất trọn bộ chứng từ tiền lương năm {config.nam}
                </h2>
                <p className="text-xs text-slate-500 mt-0.5">
                  File Excel (.xlsx) chứa trang Tổng hợp năm, 12 trang Bảng chấm công (Mẫu 01a-LĐTL) và 12 trang Bảng lương (Mẫu 02-LĐTL){config.co_thang_13 ? ' + Lương Tháng 13' : ''} với công thức liên kết sống.
                </p>
              </div>
              <div className="flex flex-wrap items-center gap-2">
                <button
                  type="button"
                  onClick={() => exportPayrollWorkbookToExcel(dossier, config, result, { mode: 'FULL_YEAR' })}
                  className="inline-flex items-center gap-1.5 rounded-md bg-[#1E3A5F] px-4 py-2 text-xs font-medium text-white hover:bg-[#162C49] cursor-pointer"
                >
                  <FileSpreadsheet className="h-4 w-4" />
                  Xuất trọn bộ Excel có công thức
                </button>
                <button
                  type="button"
                  onClick={() => setPrintMode({ type: 'ANNUAL_SUMMARY' })}
                  className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3.5 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 cursor-pointer"
                >
                  <Printer className="h-3.5 w-3.5" />
                  In / PDF Tổng hợp năm (A4 ngang)
                </button>
              </div>
            </div>

            <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-4 pt-3 border-t border-slate-100">
              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1">
                  Người lập biểu / Chấm công
                </label>
                <input
                  type="text"
                  placeholder="Họ tên người lập biểu"
                  className={INPUT_CLASS}
                  value={config.nguoi_lap_bieu}
                  onChange={(e) => commitConfig({ ...config, nguoi_lap_bieu: e.target.value })}
                />
              </div>
              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1">
                  Ngày lập chứng từ
                </label>
                <input
                  type="date"
                  className={`${INPUT_CLASS} font-mono`}
                  value={config.ngay_lap}
                  onChange={(e) => commitConfig({ ...config, ngay_lap: e.target.value })}
                />
              </div>
              <div className="flex items-end text-xs text-slate-500">
                Kế toán trưởng ({dossier.thue_ke_toan?.ho_ten_ke_toan_truong || 'chưa nhập'}) và Giám đốc ({dossier.nguoi_dai_dien?.[0]?.ho_ten || 'chưa nhập'}) được lấy tự động từ hồ sơ doanh nghiệp.
              </div>
            </div>
          </div>

          {/* Bảng I: Tổng hợp cả năm theo nhân sự */}
          <div className="rounded-lg border border-slate-200 bg-white overflow-x-auto">
            <div className="border-b border-slate-200 px-5 py-3">
              <h3 className="font-display text-sm font-bold text-slate-900">
                I. Tổng hợp thu nhập, bảo hiểm và thuế TNCN cả năm theo từng nhân sự
              </h3>
            </div>
            <table className="w-full border-collapse text-xs">
              <thead>
                <tr className="border-b border-slate-200 bg-slate-50 text-[11px] font-semibold text-slate-600">
                  <th className="px-3 py-2.5 text-left">Mã NV</th>
                  <th className="px-3 py-2.5 text-left">Họ và tên</th>
                  <th className="px-3 py-2.5 text-left">Chức danh</th>
                  <th className="px-2.5 py-2.5 text-right">Tháng</th>
                  <th className="px-2.5 py-2.5 text-right">Tổng công</th>
                  <th className="px-2.5 py-2.5 text-right">Tổng thu nhập</th>
                  <th className="px-2.5 py-2.5 text-right">Lương T13</th>
                  <th className="px-2.5 py-2.5 text-right">BHXH NLĐ</th>
                  <th className="px-2.5 py-2.5 text-right">Thuế TNCN</th>
                  <th className="px-2.5 py-2.5 text-right text-emerald-800">Thực lĩnh</th>
                  <th className="px-2.5 py-2.5 text-right">BHXH DN</th>
                  <th className="px-3 py-2.5 text-right text-[#1E3A5F]">Tổng chi phí DN</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-200">
                {result.byEmployee.map((item) => (
                  <tr key={item.emp.id} className="hover:bg-slate-50/70">
                    <td className="px-3 py-2 font-mono text-slate-600">{item.emp.ma_nv}</td>
                    <td className="px-3 py-2 font-medium text-slate-900 whitespace-nowrap">{item.emp.ho_ten}</td>
                    <td className="px-3 py-2 text-slate-600 whitespace-nowrap">{item.emp.chuc_danh}</td>
                    <td className="px-2.5 py-2 text-right font-mono tabular-nums">{item.so_thang_lam_viec}</td>
                    <td className="px-2.5 py-2 text-right font-mono tabular-nums">{item.tong_cong_nam}</td>
                    <td className="px-2.5 py-2 text-right font-mono font-medium tabular-nums">{formatVnd(item.tong_thu_nhap)}</td>
                    <td className="px-2.5 py-2 text-right font-mono tabular-nums">{formatVnd(item.luong_thang_13)}</td>
                    <td className="px-2.5 py-2 text-right font-mono tabular-nums">{formatVnd(item.tong_bh_nld)}</td>
                    <td className="px-2.5 py-2 text-right font-mono tabular-nums text-amber-800">{formatVnd(item.tong_thue_tncn)}</td>
                    <td className="px-2.5 py-2 text-right font-mono font-semibold tabular-nums text-emerald-800">{formatVnd(item.tong_thuc_linh)}</td>
                    <td className="px-2.5 py-2 text-right font-mono tabular-nums">{formatVnd(item.tong_bh_dn)}</td>
                    <td className="px-3 py-2 text-right font-mono font-bold tabular-nums text-[#1E3A5F]">{formatVnd(item.tong_chi_phi_dn)}</td>
                  </tr>
                ))}
              </tbody>
              <tfoot>
                <tr className="border-t-2 border-slate-300 bg-slate-50 font-bold text-slate-900">
                  <td colSpan={5} className="px-3 py-2.5 uppercase">Tổng cộng cả năm</td>
                  <td className="px-2.5 py-2.5 text-right font-mono tabular-nums">{formatVnd(result.grandTotals.tong_thu_nhap)}</td>
                  <td className="px-2.5 py-2.5 text-right font-mono tabular-nums">{formatVnd(result.month13?.totals.tong_thu_nhap ?? 0)}</td>
                  <td className="px-2.5 py-2.5 text-right font-mono tabular-nums">{formatVnd(result.grandTotals.tong_bh_nld)}</td>
                  <td className="px-2.5 py-2.5 text-right font-mono tabular-nums text-amber-800">{formatVnd(result.grandTotals.tong_thue_tncn)}</td>
                  <td className="px-2.5 py-2.5 text-right font-mono tabular-nums text-emerald-800">{formatVnd(result.grandTotals.tong_thuc_linh)}</td>
                  <td className="px-2.5 py-2.5 text-right font-mono tabular-nums">{formatVnd(result.grandTotals.tong_bh_dn)}</td>
                  <td className="px-3 py-2.5 text-right font-mono tabular-nums text-[#1E3A5F]">{formatVnd(result.grandTotals.tong_chi_phi_dn)}</td>
                </tr>
              </tfoot>
            </table>
          </div>

          {/* Bảng II: Phân bổ chi phí theo từng tháng */}
          <div className="rounded-lg border border-slate-200 bg-white overflow-x-auto">
            <div className="border-b border-slate-200 px-5 py-3">
              <h3 className="font-display text-sm font-bold text-slate-900">
                II. Chi tiết quỹ lương theo từng tháng ({config.co_thang_13 ? '12 tháng + Tháng 13' : '12 tháng'})
              </h3>
            </div>
            <table className="w-full border-collapse text-xs">
              <thead>
                <tr className="border-b border-slate-200 bg-slate-50 text-[11px] font-semibold text-slate-600">
                  <th className="px-3 py-2.5 text-left">Kỳ lương</th>
                  <th className="px-2.5 py-2.5 text-right">Công chuẩn</th>
                  <th className="px-2.5 py-2.5 text-right">Tổng Gross</th>
                  <th className="px-2.5 py-2.5 text-right">BHXH NLĐ</th>
                  <th className="px-2.5 py-2.5 text-right">Thuế TNCN</th>
                  <th className="px-2.5 py-2.5 text-right text-emerald-800">Thực lĩnh</th>
                  <th className="px-2.5 py-2.5 text-right">BHXH DN</th>
                  <th className="px-2.5 py-2.5 text-right text-[#1E3A5F]">Tổng chi phí DN</th>
                  <th className="px-3 py-2.5 text-right">Thao tác</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-200">
                {[...result.months, ...(result.month13 ? [result.month13] : [])].map((mObj) => (
                  <tr key={mObj.month} className="hover:bg-slate-50/70">
                    <td className="px-3 py-2 font-medium text-slate-900">{mObj.label}</td>
                    <td className="px-2.5 py-2 text-right font-mono tabular-nums text-slate-600">
                      {mObj.month === 13 ? '—' : mObj.cong_chuan}
                    </td>
                    <td className="px-2.5 py-2 text-right font-mono tabular-nums">{formatVnd(mObj.totals.tong_thu_nhap)}</td>
                    <td className="px-2.5 py-2 text-right font-mono tabular-nums">{formatVnd(mObj.totals.tong_bh_nld)}</td>
                    <td className="px-2.5 py-2 text-right font-mono tabular-nums text-amber-800">{formatVnd(mObj.totals.thue_tncn)}</td>
                    <td className="px-2.5 py-2 text-right font-mono font-medium tabular-nums text-emerald-800">{formatVnd(mObj.totals.thuc_linh)}</td>
                    <td className="px-2.5 py-2 text-right font-mono tabular-nums">{formatVnd(mObj.totals.tong_bh_dn)}</td>
                    <td className="px-2.5 py-2 text-right font-mono font-bold tabular-nums text-[#1E3A5F]">{formatVnd(mObj.totals.tong_chi_phi_dn)}</td>
                    <td className="px-3 py-2 text-right whitespace-nowrap space-x-2">
                      <button
                        type="button"
                        onClick={() => {
                          setSelectedMonth(mObj.month);
                          setSubTab('payroll');
                        }}
                        className="text-xs font-medium text-[#1E3A5F] hover:underline cursor-pointer"
                      >
                        Mở bảng lương
                      </button>
                      <button
                        type="button"
                        onClick={() => setPrintMode({ type: 'PAYROLL', month: mObj.month })}
                        className="text-xs text-slate-600 hover:text-slate-900 hover:underline cursor-pointer"
                      >
                        In
                      </button>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      )}
    </div>
  );
};

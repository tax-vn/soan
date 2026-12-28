import React, { useEffect, useMemo, useRef, useState } from 'react';
import { ChevronDown, MapPin, Search, X } from 'lucide-react';
import { TINH_THANH_PHO_VN } from '../data/catalogs';
import {
  getXaPhuongByTinh,
  matchProvinceName,
  normalizeAdminSearch,
  parseFullAddress,
} from '../data/vnAdminDivisions';

const baseInputCls =
  'w-full rounded-md border border-slate-300 bg-white px-3 py-2 text-sm text-slate-900 placeholder:text-slate-400 focus:border-[#1E3A5F] focus:outline-none focus:ring-2 focus:ring-[#1E3A5F]/15 transition-colors';

function stripAdminPrefix(name: string): string {
  return normalizeAdminSearch(name).replace(/^(phuong|xa|dac khu|thi tran)\s+/, '');
}

function getAdminBadge(name: string): { label: string; cls: string } | null {
  const lower = name.toLowerCase();
  if (lower.startsWith('đặc khu ')) {
    return { label: 'Đặc khu', cls: 'bg-amber-50 text-amber-800 border-amber-200' };
  }
  if (lower.startsWith('phường ')) {
    return { label: 'Phường', cls: 'bg-blue-50 text-[#1E3A5F] border-blue-200' };
  }
  if (lower.startsWith('xã ')) {
    return { label: 'Xã', cls: 'bg-emerald-50 text-emerald-800 border-emerald-200' };
  }
  return null;
}

export interface WardComboboxProps {
  province: string;
  value: string;
  onChange: (value: string) => void;
  placeholder?: string;
  className?: string;
}

/**
 * Ô chọn lọc Xã / Phường / Đặc khu theo Tỉnh / Thành phố (34 tỉnh - 3.321 đơn vị hành chính).
 * Hỗ trợ lọc không dấu, chọn bằng chuột hoặc phím mũi tên, đồng thời vẫn cho phép giữ giá trị tự nhập.
 */
export const WardCombobox: React.FC<WardComboboxProps> = ({
  province,
  value,
  onChange,
  placeholder,
  className = '',
}) => {
  const [open, setOpen] = useState(false);
  const [isFiltering, setIsFiltering] = useState(false);
  const [highlightIndex, setHighlightIndex] = useState(0);

  const containerRef = useRef<HTMLDivElement>(null);
  const inputRef = useRef<HTMLInputElement>(null);
  const listRef = useRef<HTMLDivElement>(null);

  const resolvedProvince = useMemo(() => matchProvinceName(province) || province, [province]);
  const allWards = useMemo(() => getXaPhuongByTinh(resolvedProvince), [resolvedProvince]);

  const filteredWards = useMemo(() => {
    if (!isFiltering || !value.trim()) {
      return allWards;
    }
    const q = normalizeAdminSearch(value);
    const qShort = stripAdminPrefix(value);

    const scored: Array<{ ward: string; score: number }> = [];
    for (const ward of allWards) {
      const fullNorm = normalizeAdminSearch(ward);
      const shortNorm = stripAdminPrefix(ward);
      let score = 0;

      if (fullNorm === q || shortNorm === q || (qShort && shortNorm === qShort)) {
        score = 400;
      } else if (shortNorm.startsWith(q) || (qShort && shortNorm.startsWith(qShort))) {
        score = 300;
      } else if (fullNorm.startsWith(q)) {
        score = 200;
      } else if (fullNorm.includes(q) || (qShort && shortNorm.includes(qShort))) {
        score = 100;
      }

      if (score > 0) {
        scored.push({ ward, score });
      }
    }

    scored.sort((a, b) => b.score - a.score || a.ward.localeCompare(b.ward, 'vi'));
    return scored.map((s) => s.ward);
  }, [allWards, isFiltering, value]);

  // Đóng dropdown khi bấm ra ngoài
  useEffect(() => {
    if (!open) return;
    const handlePointerDown = (e: MouseEvent) => {
      if (containerRef.current && !containerRef.current.contains(e.target as Node)) {
        setOpen(false);
        setIsFiltering(false);
      }
    };
    document.addEventListener('mousedown', handlePointerDown);
    return () => document.removeEventListener('mousedown', handlePointerDown);
  }, [open]);

  // Đặt lại vị trí highlight khi danh sách lọc thay đổi
  useEffect(() => {
    if (!open) return;
    const exactIdx = filteredWards.findIndex(
      (w) => normalizeAdminSearch(w) === normalizeAdminSearch(value)
    );
    setHighlightIndex(exactIdx >= 0 ? exactIdx : 0);
  }, [open, filteredWards, value]);

  // Cuộn mục đang highlight vào vùng nhìn thấy
  useEffect(() => {
    if (!open || !listRef.current) return;
    const activeEl = listRef.current.querySelector<HTMLButtonElement>(
      `[data-ward-idx="${highlightIndex}"]`
    );
    if (activeEl) {
      activeEl.scrollIntoView({ block: 'nearest' });
    }
  }, [open, highlightIndex]);

  const handleSelect = (ward: string) => {
    onChange(ward);
    setOpen(false);
    setIsFiltering(false);
  };

  const handleKeyDown = (e: React.KeyboardEvent<HTMLInputElement>) => {
    if (e.key === 'ArrowDown') {
      e.preventDefault();
      if (!open) {
        setOpen(true);
      } else if (filteredWards.length > 0) {
        setHighlightIndex((prev) => (prev + 1) % filteredWards.length);
      }
    } else if (e.key === 'ArrowUp') {
      e.preventDefault();
      if (!open) {
        setOpen(true);
      } else if (filteredWards.length > 0) {
        setHighlightIndex((prev) => (prev - 1 + filteredWards.length) % filteredWards.length);
      }
    } else if (e.key === 'Enter' && open && filteredWards.length > 0) {
      e.preventDefault();
      handleSelect(filteredWards[Math.min(highlightIndex, filteredWards.length - 1)]);
    } else if (e.key === 'Escape') {
      setOpen(false);
      setIsFiltering(false);
    }
  };

  const computedPlaceholder =
    placeholder ||
    (allWards.length > 0
      ? `Chọn hoặc gõ lọc (${allWards.length} xã/phường)...`
      : 'Chọn Tỉnh/TP trước hoặc nhập xã/phường');

  return (
    <div ref={containerRef} className={`relative ${className}`}>
      <div className="relative">
        <input
          ref={inputRef}
          type="text"
          role="combobox"
          aria-expanded={open}
          aria-autocomplete="list"
          className={`${baseInputCls} pr-14`}
          placeholder={computedPlaceholder}
          value={value}
          onFocus={() => {
            setOpen(true);
            setIsFiltering(false);
          }}
          onClick={() => {
            if (!open) {
              setOpen(true);
              setIsFiltering(false);
            }
          }}
          onChange={(e) => {
            onChange(e.target.value);
            setIsFiltering(true);
            if (!open) setOpen(true);
          }}
          onKeyDown={handleKeyDown}
        />

        <div className="absolute inset-y-0 right-1.5 flex items-center gap-0.5">
          {value && (
            <button
              type="button"
              tabIndex={-1}
              title="Xóa xã/phường"
              onClick={(e) => {
                e.stopPropagation();
                onChange('');
                setIsFiltering(false);
                setOpen(true);
                inputRef.current?.focus();
              }}
              className="rounded p-1 text-slate-400 hover:bg-slate-100 hover:text-slate-700 transition-colors"
            >
              <X className="h-3.5 w-3.5" />
            </button>
          )}
          <button
            type="button"
            tabIndex={-1}
            title="Mở danh sách xã/phường/đặc khu"
            onClick={(e) => {
              e.stopPropagation();
              if (open) {
                setOpen(false);
                setIsFiltering(false);
              } else {
                setOpen(true);
                setIsFiltering(false);
                inputRef.current?.focus();
              }
            }}
            className="rounded p-1 text-slate-500 hover:bg-slate-100 hover:text-slate-800 transition-colors"
          >
            <ChevronDown
              className={`h-4 w-4 transition-transform ${open ? 'rotate-180 text-[#1E3A5F]' : ''}`}
            />
          </button>
        </div>
      </div>

      {open && (
        <div className="absolute left-0 right-0 z-30 mt-1 overflow-hidden rounded-lg border border-slate-200 bg-white shadow-xl">
          <div className="flex items-center justify-between gap-2 border-b border-slate-100 bg-slate-50 px-3 py-1.5 text-[11px] text-slate-600">
            <span className="flex items-center gap-1.5 truncate font-medium text-slate-700">
              <Search className="h-3 w-3 shrink-0 text-slate-400" />
              <span className="truncate">{resolvedProvince || 'Chưa chọn Tỉnh / Thành phố'}</span>
            </span>
            <span className="shrink-0 font-mono text-[11px] text-slate-500">
              {isFiltering && value.trim()
                ? `${filteredWards.length}/${allWards.length}`
                : `${allWards.length} đơn vị`}
            </span>
          </div>

          <div ref={listRef} className="max-h-60 overflow-y-auto py-1">
            {allWards.length === 0 ? (
              <div className="px-3 py-3 text-xs text-slate-500">
                Vui lòng chọn Tỉnh / Thành phố để hiển thị danh sách Xã / Phường / Đặc khu.
              </div>
            ) : filteredWards.length === 0 ? (
              <div className="px-3 py-3 text-xs text-slate-500">
                Không tìm thấy đơn vị khớp &ldquo;{value}&rdquo; thuộc {resolvedProvince}. Bạn vẫn có thể giữ nguyên nội dung đang nhập.
              </div>
            ) : (
              filteredWards.map((ward, idx) => {
                const isSelected = normalizeAdminSearch(ward) === normalizeAdminSearch(value);
                const isHighlighted = idx === highlightIndex;
                const badge = getAdminBadge(ward);
                return (
                  <button
                    key={ward}
                    type="button"
                    data-ward-idx={idx}
                    onMouseDown={(e) => {
                      e.preventDefault();
                      handleSelect(ward);
                    }}
                    onMouseEnter={() => setHighlightIndex(idx)}
                    className={`flex w-full items-center justify-between gap-2 px-3 py-1.5 text-left text-sm transition-colors ${
                      isSelected
                        ? 'bg-[#1E3A5F]/10 font-medium text-[#1E3A5F]'
                        : isHighlighted
                        ? 'bg-slate-100 text-slate-900'
                        : 'text-slate-700 hover:bg-slate-50'
                    }`}
                  >
                    <span className="truncate">{ward}</span>
                    {badge && (
                      <span
                        className={`shrink-0 rounded border px-1.5 py-0.5 text-[10px] font-medium ${badge.cls}`}
                      >
                        {badge.label}
                      </span>
                    )}
                  </button>
                );
              })
            )}
          </div>
        </div>
      )}
    </div>
  );
};

export interface StructuredAddressFieldProps {
  label: string;
  value: string;
  onChange: (fullAddress: string) => void;
  defaultProvince?: string;
  placeholder?: string;
  headquartersAddress?: string;
  includeVietnam?: boolean;
}

/**
 * Ô nhập địa chỉ một dòng (dùng cho Thành viên, Người đại diện, CSH hưởng lợi, Địa chỉ thuế, Người nộp)
 * kèm bộ chọn nhanh Tỉnh/TP -> Xã/Phường/Đặc khu (không cần đánh máy thủ công).
 */
export const StructuredAddressField: React.FC<StructuredAddressFieldProps> = ({
  label,
  value,
  onChange,
  defaultProvince = 'Thành phố Hà Nội',
  placeholder = 'Số nhà, đường, xã/phường/đặc khu, tỉnh/thành phố',
  headquartersAddress,
  includeVietnam = false,
}) => {
  const [showPicker, setShowPicker] = useState(false);

  const parsed = useMemo(
    () => parseFullAddress(value, defaultProvince),
    [value, defaultProvince]
  );

  const [soNha, setSoNha] = useState(parsed.soNhaDuong);
  const [xaPhuong, setXaPhuong] = useState(parsed.xaPhuong);
  const [tinh, setTinh] = useState(parsed.tinhThanhPho);
  const lastEmittedRef = useRef<string | null>(null);

  // Đồng bộ lại các phần tách khi mở bộ chọn hoặc khi giá trị thay đổi từ bên ngoài (vd: copy trụ sở / nhập Excel)
  useEffect(() => {
    if (!showPicker) return;
    if (lastEmittedRef.current === value) {
      return;
    }
    const next = parseFullAddress(value, defaultProvince);
    setSoNha(next.soNhaDuong);
    setXaPhuong(next.xaPhuong);
    setTinh(next.tinhThanhPho);
  }, [showPicker, value, defaultProvince]);

  const composeAddress = (nextSoNha: string, nextXa: string, nextTinh: string) => {
    const s = nextSoNha.trim();
    const x = nextXa.trim();
    const t = nextTinh.trim();
    if (!s && !x) {
      lastEmittedRef.current = '';
      onChange('');
      return;
    }
    const parts = [s, x, t].filter(Boolean);
    if (includeVietnam && parts.length > 0) {
      parts.push('Việt Nam');
    }
    const composed = parts.join(', ');
    lastEmittedRef.current = composed;
    onChange(composed);
  };

  return (
    <div className="space-y-2">
      <div className="flex flex-wrap items-center justify-between gap-2">
        <label className="text-xs font-medium text-slate-700">{label}</label>
        <div className="flex items-center gap-1.5">
          {headquartersAddress && headquartersAddress.trim() && (
            <button
              type="button"
              onClick={() => onChange(headquartersAddress)}
              className="rounded border border-slate-200 bg-white px-2 py-0.5 text-[11px] font-medium text-slate-600 hover:border-slate-300 hover:bg-slate-50 hover:text-slate-900 transition-colors"
            >
              Dùng địa chỉ trụ sở
            </button>
          )}
          <button
            type="button"
            onClick={() => setShowPicker((prev) => !prev)}
            className={`inline-flex items-center gap-1 rounded border px-2 py-0.5 text-[11px] font-medium transition-colors ${
              showPicker
                ? 'border-[#1E3A5F] bg-[#1E3A5F] text-white'
                : 'border-slate-200 bg-slate-50 text-[#1E3A5F] hover:border-[#1E3A5F]/40 hover:bg-blue-50/60'
            }`}
          >
            <MapPin className="h-3 w-3" />
            {showPicker ? 'Ẩn chọn nhanh' : 'Chọn Tỉnh / Xã, Phường'}
          </button>
        </div>
      </div>

      <input
        type="text"
        className={baseInputCls}
        placeholder={placeholder}
        value={value}
        onChange={(e) => onChange(e.target.value)}
      />

      {showPicker && (
        <div className="grid grid-cols-1 gap-2.5 rounded-md border border-slate-200 bg-slate-50/90 p-3 md:grid-cols-3">
          <div>
            <label className="mb-1 block text-[11px] font-medium text-slate-600">
              1. Tỉnh / Thành phố
            </label>
            <select
              className={baseInputCls}
              value={tinh}
              onChange={(e) => {
                const nextTinh = e.target.value;
                const wardsOfNew = getXaPhuongByTinh(nextTinh);
                const keepXa = wardsOfNew.some(
                  (w) => normalizeAdminSearch(w) === normalizeAdminSearch(xaPhuong)
                )
                  ? xaPhuong
                  : '';
                setTinh(nextTinh);
                setXaPhuong(keepXa);
                composeAddress(soNha, keepXa, nextTinh);
              }}
            >
              {TINH_THANH_PHO_VN.map((p) => (
                <option key={p} value={p}>
                  {p}
                </option>
              ))}
            </select>
          </div>
          <div>
            <label className="mb-1 block text-[11px] font-medium text-slate-600">
              2. Xã / Phường / Đặc khu
            </label>
            <WardCombobox
              province={tinh}
              value={xaPhuong}
              onChange={(nextXa) => {
                setXaPhuong(nextXa);
                composeAddress(soNha, nextXa, tinh);
              }}
            />
          </div>
          <div>
            <label className="mb-1 block text-[11px] font-medium text-slate-600">
              3. Số nhà, đường / phố / thôn
            </label>
            <input
              type="text"
              className={baseInputCls}
              placeholder="VD: Số 18 Phố Lý Thường Kiệt"
              value={soNha}
              onChange={(e) => {
                const nextSoNha = e.target.value;
                setSoNha(nextSoNha);
                composeAddress(nextSoNha, xaPhuong, tinh);
              }}
            />
          </div>
        </div>
      )}
    </div>
  );
};

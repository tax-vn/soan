import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  BookOpen,
  Calculator,
  Cloud,
  CloudUpload,
  FileCheck2,
  FileSpreadsheet,
  Files,
  FolderKanban,
  LogIn,
  LogOut,
  Menu,
  RefreshCw,
  Save,
  Shield,
  ShieldCheck,
  X,
} from 'lucide-react';
import { AdminPermissionsPanel } from './components/AdminPermissionsPanel';
import { DossierForm, type DossierTabKey } from './components/DossierForm';
import { DossierList } from './components/DossierList';
import { ExportPreview } from './components/ExportPreview';
import { FieldGuide } from './components/FieldGuide';
import { OfflineIndicator } from './components/OfflineIndicator';
import { PayrollWorkspace } from './components/PayrollWorkspace';
import { PWAInstallButton } from './components/PWAInstallButton';
import { TemplateManager } from './components/TemplateManager';
import { DANH_MUC_VSIC, STANDARD_FIELD_KEYS, type VsicCatalogItem } from './data/catalogs';
import type { BieuMauWord, HoSoKhachHang } from './types/dossier';
import {
  clearAllLocalData,
  clearAllTemplates,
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
import { useFirebaseAuth } from './firebase/FirebaseProvider';
import {
  deleteCloudDossier,
  fetchUserDossiers,
  saveCloudDossier,
} from './firebase/dossierService';
import {
  deleteCloudTemplate,
  fetchAuthorizedCloudTemplates,
  updateCloudTemplateMetadata,
  uploadCloudTemplate,
} from './firebase/templateCloudService';
import { kiemTraHopLeHoSo, TEN_LOAI_HINH } from './utils/vietnamese';

type WorkspaceSection =
  | 'soan_ho_so'
  | 'xem_xuat'
  | 'bang_luong'
  | 'mau_word'
  | 'kho_ho_so'
  | 'huong_dan'
  | 'quan_tri';

const BASE_NAV_ITEMS: Array<{
  key: WorkspaceSection;
  label: string;
  icon: React.FC<{ className?: string }>;
}> = [
  { key: 'soan_ho_so', label: 'Soạn hồ sơ', icon: FileSpreadsheet },
  { key: 'xem_xuat', label: 'Xem trước & Xuất', icon: FileCheck2 },
  { key: 'bang_luong', label: 'Bảng lương & Chấm công', icon: Calculator },
  { key: 'mau_word', label: 'Kho mẫu Word Cloud', icon: Files },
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
  const [cloudSyncing, setCloudSyncing] = useState(false);
  const [cloudTemplatesLoading, setCloudTemplatesLoading] = useState(false);
  const [cloudError, setCloudError] = useState<string | null>(null);

  const {
    user,
    authReady,
    profileReady,
    permissionReady,
    isSuperAdmin,
    subAccountPermission,
    authBusy,
    authError,
    authErrorAction,
    canRetryWithRedirect,
    signInWithGoogle,
    signInWithGoogleRedirect,
    signOutUser,
    refreshPermission,
    clearAuthError,
  } = useFirebaseAuth();

  const knownCloudIdsRef = useRef<Set<string>>(new Set());
  const lastSyncedHashRef = useRef<Map<string, string>>(new Map());
  const debounceTimersRef = useRef<Map<string, ReturnType<typeof setTimeout>>>(new Map());
  const dossiersRef = useRef<HoSoKhachHang[]>([]);
  dossiersRef.current = dossiers;
  const templatesRef = useRef<BieuMauWord[]>([]);
  templatesRef.current = templates;

  const canSyncCloud = Boolean(authReady && profileReady && user && !sessionOnly);
  const isAuthorizedSubAccount = Boolean(
    !isSuperAdmin && subAccountPermission && subAccountPermission.status === 'ACTIVE'
  );

  const navItems = useMemo(() => {
    if (isSuperAdmin) {
      return [
        ...BASE_NAV_ITEMS,
        { key: 'quan_tri' as WorkspaceSection, label: 'Quản trị & Phân quyền', icon: Shield },
      ];
    }
    return BASE_NAV_ITEMS;
  }, [isSuperAdmin]);

  // Nếu người dùng không phải Super Admin mà đang ở tab quản trị, chuyển về trang soạn hồ sơ
  useEffect(() => {
    if (section === 'quan_tri' && !isSuperAdmin) {
      setSection('soan_ho_so');
    }
  }, [section, isSuperAdmin]);

  const reportCloudError = useCallback((err: unknown, fallbackMessage: string) => {
    const raw = err instanceof Error ? err.message : String(err);
    let parsedError = raw;
    let parsedOp = '';
    try {
      const info = JSON.parse(raw) as { error?: string; operationType?: string };
      if (typeof info?.error === 'string') parsedError = info.error;
      if (typeof info?.operationType === 'string') parsedOp = info.operationType;
    } catch {
      // Non-JSON error message
    }

    if (parsedError.includes('Quota exceeded') || parsedError.includes('resource-exhausted')) {
      setCloudError(
        'Đã vượt hạn mức Firestore miễn phí trong ngày (sẽ tự đặt lại vào ngày hôm sau).'
      );
      return;
    }
    if (
      parsedError.includes('offline') ||
      parsedError.includes('Failed to fetch') ||
      parsedError.includes('unavailable')
    ) {
      setCloudError(`${fallbackMessage} (Mất kết nối mạng hoặc Firestore tạm gián đoạn).`);
      return;
    }
    if (
      parsedError.includes('Missing or insufficient permissions') ||
      parsedError.includes('permission-denied')
    ) {
      const opHint = parsedOp ? ` · thao tác: ${parsedOp}` : '';
      setCloudError(
        `${fallbackMessage} (Từ chối quyền ghi Cloud${opHint}. Vui lòng bấm "Đồng bộ Cloud" hoặc đăng nhập lại).`
      );
      return;
    }
    setCloudError(fallbackMessage);
  }, []);

  const syncSingleDossierToCloud = useCallback(
    async (uid: string, hoso: HoSoKhachHang, force = false) => {
      const payloadHash = JSON.stringify(hoso);
      if (!force && lastSyncedHashRef.current.get(hoso.id) === payloadHash) {
        return;
      }
      await saveCloudDossier(uid, hoso, knownCloudIdsRef.current);
      lastSyncedHashRef.current.set(hoso.id, payloadHash);
    },
    []
  );

  // Đồng bộ kho biểu mẫu từ Cloud Firestore theo quyền của tài khoản hiện tại
  const syncCloudTemplates = useCallback(
    async (forceRefreshPerm = false) => {
      if (forceRefreshPerm) {
        await refreshPermission();
        return;
      }
      if (!user) {
        setTemplates([]);
        if (!sessionOnly) {
          await clearAllTemplates().catch(() => {});
        }
        return;
      }

      if (!isSuperAdmin && !isAuthorizedSubAccount) {
        setTemplates([]);
        if (!sessionOnly) {
          await clearAllTemplates().catch(() => {});
        }
        return;
      }

      setCloudTemplatesLoading(true);
      setCloudError(null);
      try {
        const cached = sessionOnly
          ? templatesRef.current
          : await getAllTemplates().catch(() => templatesRef.current);

        let cloudList = await fetchAuthorizedCloudTemplates({
          isSuperAdmin,
          permission: subAccountPermission,
          cachedTemplates: cached,
        });

        // Xóa tự động 1 lần các bản Mẫu 1, 2, 6, 10 cũ trên Cloud theo yêu cầu nạp lại từ đầu
        if (isSuperAdmin) {
          const REMOVED_PRESET_IDS = new Set([
            'tpl_stc_mau1_dntn',
            'tpl_stc_mau2_tnhh_1tv',
            'tpl_stc_06_danh_sach_thanh_vien_tnhh_2tv',
            'tpl_stc_68_danh_sach_csh_huong_loi',
          ]);
          const PURGE_FLAG = 'phaply_dkdn_purge_mau_1_2_6_10_v1';
          let alreadyPurged = false;
          try {
            alreadyPurged = localStorage.getItem(PURGE_FLAG) === 'done';
          } catch {
            alreadyPurged = false;
          }
          if (!alreadyPurged) {
            const toDelete = cloudList.filter((tpl) => REMOVED_PRESET_IDS.has(tpl.id));
            for (const tpl of toDelete) {
              await deleteCloudTemplate(tpl.id).catch(() => {});
            }
            if (toDelete.length > 0) {
              cloudList = cloudList.filter((tpl) => !REMOVED_PRESET_IDS.has(tpl.id));
            }
            try {
              localStorage.setItem(PURGE_FLAG, 'done');
            } catch {
              // Bỏ qua nếu trình duyệt chặn localStorage
            }
          }
        }

        setTemplates(cloudList);

        // Cập nhật cache IndexedDB khớp đúng với quyền được cấp (xóa mẫu không còn quyền)
        if (!sessionOnly) {
          await clearAllTemplates().catch(() => {});
          for (const tpl of cloudList) {
            await saveTemplate(tpl).catch(() => {});
          }
        }
      } catch (err) {
        reportCloudError(err, 'Không thể đồng bộ kho biểu mẫu từ Firebase Cloud.');
      } finally {
        setCloudTemplatesLoading(false);
      }
    },
    [
      user,
      isSuperAdmin,
      isAuthorizedSubAccount,
      subAccountPermission,
      sessionOnly,
      refreshPermission,
      reportCloudError,
    ]
  );

  // Khởi nạp dữ liệu cục bộ từ IndexedDB (toàn bộ mẫu mặc định cũ đã được xóa sạch)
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
        setSessionOnly(true);
        setDossiers([fallbackDossier]);
        setTemplates([]);
        setActiveDossierId(fallbackDossier.id);
      })
      .finally(() => {
        if (mounted) setLoading(false);
      });
    return () => {
      mounted = false;
    };
  }, []);

  // Tự động tải kho biểu mẫu Cloud khi xác thực & phân quyền đã sẵn sàng
  useEffect(() => {
    if (!authReady || !permissionReady || loading) return;
    void syncCloudTemplates(false);
  }, [authReady, permissionReady, loading, syncCloudTemplates]);

  // Khi người dùng đăng nhập Google & hồ sơ tài khoản đã sẵn sàng: tải và gộp hồ sơ khách hàng từ Cloud Firestore
  useEffect(() => {
    if (!authReady || !profileReady || !user || loading) {
      if (!user) {
        knownCloudIdsRef.current.clear();
        lastSyncedHashRef.current.clear();
        setCloudError(null);
      }
      return;
    }

    let cancelled = false;
    const uid = user.uid;

    const loadCloudDossiers = async () => {
      setCloudSyncing(true);
      setCloudError(null);
      try {
        const cloudDossiers = await fetchUserDossiers(uid);
        if (cancelled) return;

        knownCloudIdsRef.current = new Set(cloudDossiers.map((d) => d.id));
        cloudDossiers.forEach((d) => {
          lastSyncedHashRef.current.set(d.id, JSON.stringify(d));
        });

        const mergedMap = new Map<string, HoSoKhachHang>();
        for (const localItem of dossiersRef.current) {
          mergedMap.set(localItem.id, localItem);
        }
        for (const cloudItem of cloudDossiers) {
          const existingLocal = mergedMap.get(cloudItem.id);
          if (
            !existingLocal ||
            cloudItem.ngay_cap_nhat.localeCompare(existingLocal.ngay_cap_nhat) >= 0
          ) {
            mergedMap.set(cloudItem.id, cloudItem);
            if (!sessionOnly) {
              void saveDossier(cloudItem);
            }
          }
        }

        const mergedList = Array.from(mergedMap.values()).sort((a, b) =>
          b.ngay_cap_nhat.localeCompare(a.ngay_cap_nhat)
        );
        setDossiers(mergedList);
        if (mergedList.length > 0 && !mergedMap.has(activeDossierId)) {
          setActiveDossierId(mergedList[0].id);
        }
      } catch (err) {
        if (!cancelled) {
          reportCloudError(err, 'Không thể tải danh sách hồ sơ từ Firebase Firestore.');
        }
      } finally {
        if (!cancelled) setCloudSyncing(false);
      }
    };

    void loadCloudDossiers();

    return () => {
      cancelled = true;
    };
  }, [authReady, profileReady, user, loading, sessionOnly, reportCloudError]);

  // Dọn dẹp các bộ hẹn giờ debounce khi component bị unmount
  useEffect(() => {
    return () => {
      debounceTimersRef.current.forEach((timer) => clearTimeout(timer));
      debounceTimersRef.current.clear();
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

  // Lưu thay đổi hồ sơ cục bộ tức thì và đồng bộ Cloud có debounce (>= 1.5s) để tối ưu hạn mức ghi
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
      if (canSyncCloud && user) {
        const uid = user.uid;
        const existingTimer = debounceTimersRef.current.get(stamped.id);
        if (existingTimer) clearTimeout(existingTimer);
        const timer = setTimeout(() => {
          debounceTimersRef.current.delete(stamped.id);
          void syncSingleDossierToCloud(uid, stamped).catch((err) => {
            reportCloudError(err, 'Không thể tự động đồng bộ hồ sơ lên Cloud.');
          });
        }, 1500);
        debounceTimersRef.current.set(stamped.id, timer);
      }
    },
    [sessionOnly, canSyncCloud, user, syncSingleDossierToCloud, reportCloudError]
  );

  const handleExplicitSave = async () => {
    if (!activeDossier) return;
    if (sessionOnly) {
      setSaveNotice('Đang ở chế độ phiên (RAM)');
      setTimeout(() => setSaveNotice(null), 2200);
      return;
    }
    await saveDossier(activeDossier);
    if (canSyncCloud && user) {
      const pendingTimer = debounceTimersRef.current.get(activeDossier.id);
      if (pendingTimer) {
        clearTimeout(pendingTimer);
        debounceTimersRef.current.delete(activeDossier.id);
      }
      setCloudSyncing(true);
      setCloudError(null);
      try {
        await syncSingleDossierToCloud(user.uid, activeDossier, true);
        setSaveNotice('Đã lưu cục bộ & Cloud');
      } catch (err) {
        reportCloudError(err, 'Đã lưu cục bộ nhưng chưa thể đồng bộ lên Cloud.');
        setSaveNotice('Đã lưu cục bộ');
      } finally {
        setCloudSyncing(false);
      }
    } else {
      setSaveNotice('Đã lưu cục bộ');
    }
    setTimeout(() => setSaveNotice(null), 2400);
  };

  const handleManualCloudSyncAll = async () => {
    if (!canSyncCloud || !user) return;
    setCloudSyncing(true);
    setCloudError(null);
    try {
      const uid = user.uid;
      for (const item of dossiersRef.current) {
        await syncSingleDossierToCloud(uid, item);
      }
      const cloudDossiers = await fetchUserDossiers(uid);
      knownCloudIdsRef.current = new Set(cloudDossiers.map((d) => d.id));
      for (const cloudItem of cloudDossiers) {
        lastSyncedHashRef.current.set(cloudItem.id, JSON.stringify(cloudItem));
        await saveDossier(cloudItem);
      }
      const refreshed = await getAllDossiers();
      setDossiers(refreshed);
      await syncCloudTemplates(false);
      setSaveNotice(`Đã đồng bộ ${cloudDossiers.length} hồ sơ & kho mẫu Cloud`);
      setTimeout(() => setSaveNotice(null), 2600);
    } catch (err) {
      reportCloudError(err, 'Đồng bộ Cloud không thành công. Vui lòng thử lại.');
    } finally {
      setCloudSyncing(false);
    }
  };

  const handleCreateNewDossier = async () => {
    const fresh = createBlankDossier();
    if (sessionOnly) {
      setDossiers((prev) => [fresh, ...prev]);
    } else {
      await saveDossier(fresh);
      const refreshed = await getAllDossiers();
      setDossiers(refreshed);
      if (canSyncCloud && user) {
        void syncSingleDossierToCloud(user.uid, fresh, true).catch((err) => {
          reportCloudError(err, 'Không thể đồng bộ hồ sơ mới lên Cloud.');
        });
      }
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
      if (canSyncCloud && user) {
        void syncSingleDossierToCloud(user.uid, cloned, true).catch((err) => {
          reportCloudError(err, 'Không thể đồng bộ bản sao lên Cloud.');
        });
      }
    }
    setActiveDossierId(cloned.id);
    setSection('soan_ho_so');
    setActiveTab('doanh_nghiep');
  };

  const handleDeleteDossier = async (id: string) => {
    const pendingTimer = debounceTimersRef.current.get(id);
    if (pendingTimer) {
      clearTimeout(pendingTimer);
      debounceTimersRef.current.delete(id);
    }
    if (sessionOnly) {
      const remaining = dossiers.filter((d) => d.id !== id);
      setDossiers(remaining);
      if (activeDossierId === id && remaining.length > 0) {
        setActiveDossierId(remaining[0].id);
      }
      return;
    }
    await deleteDossier(id);
    if (canSyncCloud && user && knownCloudIdsRef.current.has(id)) {
      try {
        await deleteCloudDossier(user.uid, id, knownCloudIdsRef.current);
        lastSyncedHashRef.current.delete(id);
      } catch (err) {
        reportCloudError(err, 'Đã xóa trên máy nhưng chưa thể xóa bản sao trên Cloud.');
      }
    }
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
      if (canSyncCloud && user) {
        try {
          await syncSingleDossierToCloud(user.uid, item, true);
        } catch (err) {
          reportCloudError(err, 'Một số hồ sơ đã nhập chưa đồng bộ được lên Cloud.');
        }
      }
    }
    const refreshed = await getAllDossiers();
    setDossiers(refreshed);
    if (refreshed.length > 0) setActiveDossierId(refreshed[0].id);
  };

  // Super Admin only: Lưu hoặc cập nhật biểu mẫu trên Cloud Firestore + cập nhật cache cục bộ
  const handleSaveTemplate = async (tpl: BieuMauWord) => {
    if (!isSuperAdmin || !user) {
      throw new Error('Chỉ tài khoản quản trị tối cao mới có quyền tải lên hoặc chỉnh sửa biểu mẫu Cloud.');
    }

    const existing = templatesRef.current.find((t) => t.id === tpl.id);
    let savedTpl: BieuMauWord;
    if (existing && existing.nguon_luu === 'CLOUD') {
      await updateCloudTemplateMetadata(tpl);
      savedTpl = { ...tpl, nguon_luu: 'CLOUD' };
    } else {
      savedTpl = await uploadCloudTemplate(user, tpl);
    }

    if (!sessionOnly) {
      await saveTemplate(savedTpl);
    }
    setTemplates((prev) => {
      const exists = prev.some((t) => t.id === savedTpl.id);
      return exists ? prev.map((t) => (t.id === savedTpl.id ? savedTpl : t)) : [savedTpl, ...prev];
    });
  };

  // Super Admin only: Xóa 1 biểu mẫu khỏi Cloud Firestore + cache cục bộ
  const handleDeleteTemplate = async (id: string) => {
    if (!isSuperAdmin) {
      throw new Error('Chỉ tài khoản quản trị tối cao mới có quyền xóa biểu mẫu Cloud.');
    }
    await deleteCloudTemplate(id);
    if (!sessionOnly) {
      await deleteTemplate(id).catch(() => {});
    }
    setTemplates((prev) => prev.filter((t) => t.id !== id));
  };

  // Super Admin only: Xóa sạch toàn bộ kho mẫu Cloud + cục bộ
  const handleClearAllTemplates = async () => {
    if (!isSuperAdmin) {
      throw new Error('Chỉ tài khoản quản trị tối cao mới có quyền xóa kho mẫu Cloud.');
    }
    for (const tpl of templatesRef.current) {
      await deleteCloudTemplate(tpl.id);
    }
    if (!sessionOnly) {
      await clearAllTemplates().catch(() => {});
    }
    setTemplates([]);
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
    if (!sessionOnly) {
      await saveDossier(freshDossier);
    }
    setDossiers([freshDossier]);
    setTemplates([]);
    setVsicCatalog(DANH_MUC_VSIC);
    setVsicCatalogSource(DEFAULT_VSIC_SOURCE);
    setIsCustomVsicCatalog(false);
    setActiveDossierId(freshDossier.id);
    setConfirmWipe(false);
    setSaveNotice('Đã xóa sạch dữ liệu trên máy');
    setTimeout(() => setSaveNotice(null), 2500);
    if (user && (isSuperAdmin || isAuthorizedSubAccount)) {
      void syncCloudTemplates(false);
    }
  };

  const activeSectionLabel =
    navItems.find((n) => n.key === section)?.label || 'Soạn hồ sơ';

  const accountRoleLabel = useMemo(() => {
    if (!user) return null;
    if (isSuperAdmin) return 'Quản trị tối cao (Super Admin)';
    if (!permissionReady) return 'Đang kiểm tra phân quyền...';
    if (subAccountPermission?.status === 'ACTIVE') {
      return subAccountPermission.role === 'MANAGER'
        ? 'Trưởng nhóm (được phân quyền)'
        : 'Tài khoản con (được phân quyền)';
    }
    if (subAccountPermission?.status === 'SUSPENDED') {
      return 'Tài khoản đang tạm khóa';
    }
    return 'Chưa cấp quyền kho mẫu Cloud';
  }, [user, isSuperAdmin, permissionReady, subAccountPermission]);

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
          {navItems.map((item) => {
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

        {/* Tài khoản Google & Đồng bộ Cloud Firestore */}
        <div className="border-t border-slate-200 px-4 py-3 text-xs space-y-2.5 bg-slate-50/70">
          {user ? (
            <>
              <div className="flex items-center gap-2.5 min-w-0">
                {user.photoURL ? (
                  <img
                    src={user.photoURL}
                    alt={user.displayName || 'Tài khoản Google'}
                    referrerPolicy="no-referrer"
                    className="h-7 w-7 rounded-full border border-slate-200 shrink-0 object-cover"
                  />
                ) : (
                  <div className="h-7 w-7 rounded-full bg-[#1E3A5F] text-white text-xs font-semibold flex items-center justify-center shrink-0">
                    {(user.displayName || user.email || 'U').charAt(0).toUpperCase()}
                  </div>
                )}
                <div className="min-w-0 flex-1">
                  <div className="font-medium text-slate-900 truncate">
                    {user.displayName || 'Tài khoản Google'}
                  </div>
                  <div className="text-[11px] text-slate-500 truncate">{user.email}</div>
                </div>
              </div>

              {accountRoleLabel && (
                <div
                  className={`text-[11px] font-medium ${
                    isSuperAdmin
                      ? 'text-[#1E3A5F]'
                      : isAuthorizedSubAccount
                        ? 'text-emerald-700'
                        : 'text-amber-700'
                  }`}
                >
                  {accountRoleLabel}
                </div>
              )}

              <div className="flex items-center gap-2">
                <button
                  type="button"
                  disabled={!canSyncCloud || cloudSyncing || cloudTemplatesLoading}
                  onClick={handleManualCloudSyncAll}
                  className="flex-1 inline-flex items-center justify-center gap-1.5 rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-100 disabled:opacity-50 cursor-pointer"
                >
                  {cloudSyncing || cloudTemplatesLoading ? (
                    <RefreshCw className="h-3.5 w-3.5 animate-spin" />
                  ) : (
                    <CloudUpload className="h-3.5 w-3.5 text-[#1E3A5F]" />
                  )}
                  <span>
                    {cloudSyncing || cloudTemplatesLoading ? 'Đang đồng bộ...' : 'Đồng bộ Cloud'}
                  </span>
                </button>
                <button
                  type="button"
                  disabled={authBusy}
                  onClick={() => void signOutUser()}
                  title="Đăng xuất Google"
                  className="inline-flex items-center justify-center rounded-md border border-slate-300 bg-white p-1.5 text-slate-600 hover:bg-slate-100 hover:text-red-700 disabled:opacity-50 cursor-pointer"
                >
                  <LogOut className="h-3.5 w-3.5" />
                </button>
              </div>
            </>
          ) : (
            <>
              <div className="flex items-center gap-1.5 font-medium text-slate-700">
                <Cloud className="h-3.5 w-3.5 text-[#1E3A5F] shrink-0" />
                <span>Đăng nhập hệ thống Cloud</span>
              </div>
              <p className="text-[11px] text-slate-500 leading-relaxed">
                Đăng nhập Google để tải kho mẫu Word Cloud theo phân quyền và đồng bộ hồ sơ khách hàng.
              </p>
              <button
                type="button"
                disabled={!authReady || authBusy}
                onClick={() => void signInWithGoogle()}
                className="w-full inline-flex items-center justify-center gap-1.5 rounded-md bg-[#1E3A5F] px-3 py-1.5 text-xs font-medium text-white hover:bg-[#162C49] disabled:opacity-50 cursor-pointer"
              >
                <LogIn className="h-3.5 w-3.5" />
                <span>{authBusy ? 'Đang kết nối...' : 'Đăng nhập bằng Google'}</span>
              </button>
            </>
          )}

          {(authError || cloudError) && (
            <div className="rounded border border-red-200 bg-red-50 px-2.5 py-2 text-[11px] text-red-700 space-y-1.5">
              <div className="flex items-start justify-between gap-2">
                <span className="leading-relaxed break-words">{authError || cloudError}</span>
                <button
                  type="button"
                  onClick={() => {
                    clearAuthError();
                    setCloudError(null);
                  }}
                  className="text-red-600 hover:text-red-900 shrink-0 cursor-pointer"
                  aria-label="Đóng thông báo lỗi"
                >
                  <X className="h-3 w-3" />
                </button>
              </div>
              {authError && authErrorAction && (
                <a
                  href={authErrorAction.href}
                  target="_blank"
                  rel="noreferrer"
                  className="inline-block font-medium text-[#1E3A5F] underline hover:text-[#162C49]"
                >
                  {authErrorAction.label} ↗
                </a>
              )}
              {authError && canRetryWithRedirect && (
                <button
                  type="button"
                  disabled={authBusy}
                  onClick={() => void signInWithGoogleRedirect()}
                  className="w-full rounded border border-red-300 bg-white px-2 py-1 text-[11px] font-medium text-red-800 hover:bg-red-100 disabled:opacity-50 cursor-pointer"
                >
                  Thử đăng nhập chuyển hướng (Redirect)
                </button>
              )}
            </div>
          )}
        </div>

        {/* Ghi chú bảo mật dữ liệu cục bộ & kiểm soát phiên làm việc */}
        <div className="border-t border-slate-200 px-4 py-3.5 text-xs text-slate-500 leading-relaxed space-y-2.5">
          <div className="flex items-center gap-1.5 font-medium text-slate-700">
            <ShieldCheck className="h-3.5 w-3.5 text-[#1E3A5F] shrink-0" />
            <span>
              {sessionOnly
                ? 'Chế độ chỉ lưu trong phiên'
                : canSyncCloud
                  ? 'Lưu cục bộ & Cloud phân quyền'
                  : 'Lưu trữ cục bộ trên máy'}
            </span>
          </div>
          <p>
            {sessionOnly
              ? 'Mọi thay đổi chỉ nằm trong bộ nhớ tạm (RAM), không đồng bộ lên Cloud.'
              : canSyncCloud
                ? 'Hồ sơ khách hàng đồng bộ riêng tư theo tài khoản; bộ biểu mẫu đồng bộ từ Cloud theo phân quyền.'
                : 'Đăng nhập Google để sử dụng kho mẫu Cloud và đồng bộ hồ sơ.'}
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
              onGoToTemplates={() => setSection('mau_word')}
            />
          )}

          {section === 'bang_luong' && activeDossier && (
            <PayrollWorkspace dossier={activeDossier} onChange={handleDossierChange} />
          )}

          {section === 'mau_word' && (
            <TemplateManager
              templates={templates}
              isSignedIn={Boolean(user)}
              isSuperAdmin={isSuperAdmin}
              subAccountPermission={subAccountPermission}
              cloudLoading={cloudTemplatesLoading}
              onSignIn={signInWithGoogle}
              onRefreshCloud={() =>
                isSuperAdmin ? syncCloudTemplates(false) : syncCloudTemplates(true)
              }
              onSaveTemplate={handleSaveTemplate}
              onDeleteTemplate={handleDeleteTemplate}
              onClearAllTemplates={handleClearAllTemplates}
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

          {section === 'quan_tri' && isSuperAdmin && user && (
            <AdminPermissionsPanel adminUid={user.uid} cloudTemplates={templates} />
          )}
        </main>
      </div>
      <OfflineIndicator />
    </div>
  );
}

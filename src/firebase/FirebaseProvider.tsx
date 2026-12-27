import React, { createContext, useCallback, useContext, useEffect, useState } from 'react';
import {
  browserPopupRedirectResolver,
  getRedirectResult,
  onAuthStateChanged,
  signInWithPopup,
  signInWithRedirect,
  signOut,
  type User,
} from 'firebase/auth';
import { SUPER_ADMIN_EMAIL, type SubAccountPermission } from '../types/dossier';
import { fetchMySubAccountPermission } from './adminService';
import { auth, FIREBASE_PROJECT_ID, googleProvider } from './config';
import { ensureUserProfile } from './dossierService';

export interface AuthErrorAction {
  label: string;
  href: string;
}

interface FirebaseAuthContextValue {
  user: User | null;
  authReady: boolean;
  profileReady: boolean;
  permissionReady: boolean;
  isSuperAdmin: boolean;
  subAccountPermission: SubAccountPermission | null;
  authBusy: boolean;
  authError: string | null;
  authErrorAction: AuthErrorAction | null;
  canRetryWithRedirect: boolean;
  signInWithGoogle: () => Promise<void>;
  signInWithGoogleRedirect: () => Promise<void>;
  signOutUser: () => Promise<void>;
  refreshPermission: () => Promise<void>;
  clearAuthError: () => void;
}

const FirebaseAuthContext = createContext<FirebaseAuthContextValue | null>(null);

function isEmbeddedIframe(): boolean {
  try {
    return window.self !== window.top;
  } catch {
    return true;
  }
}

function mapGoogleAuthError(err: unknown): {
  message: string | null;
  action: AuthErrorAction | null;
  suggestRedirect: boolean;
} {
  const code =
    typeof err === 'object' && err !== null && 'code' in err
      ? String((err as { code?: unknown }).code)
      : '';
  const rawMessage = err instanceof Error ? err.message : '';

  if (code === 'auth/popup-closed-by-user' || code === 'auth/cancelled-popup-request') {
    return { message: null, action: null, suggestRedirect: false };
  }

  console.error('[FirebaseAuth] Google sign-in failed:', { code, rawMessage, err });

  const hostname = typeof window !== 'undefined' ? window.location.hostname : '';
  const inIframe = isEmbeddedIframe();

  if (code === 'auth/unauthorized-domain') {
    return {
      message: `Tên miền "${hostname || 'hiện tại'}" chưa được cấp phép đăng nhập Google trong Firebase (${code}). Vui lòng thêm tên miền này vào Authorized domains trong Firebase Console.`,
      action: {
        label: 'Mở cài đặt tên miền Firebase',
        href: `https://console.firebase.google.com/project/${FIREBASE_PROJECT_ID}/authentication/settings`,
      },
      suggestRedirect: false,
    };
  }

  if (code === 'auth/popup-blocked') {
    return {
      message:
        'Trình duyệt đang chặn cửa sổ đăng nhập Google (auth/popup-blocked). Vui lòng cho phép popup cho trang này rồi thử lại.',
      action: null,
      suggestRedirect: !inIframe,
    };
  }

  if (code === 'auth/operation-not-allowed') {
    return {
      message:
        'Phương thức đăng nhập Google chưa được bật trên dự án Firebase (auth/operation-not-allowed).',
      action: {
        label: 'Bật Google Sign-In trên Firebase',
        href: `https://console.firebase.google.com/project/${FIREBASE_PROJECT_ID}/authentication/providers`,
      },
      suggestRedirect: false,
    };
  }

  if (code === 'auth/network-request-failed') {
    return {
      message:
        'Không thể kết nối máy chủ xác thực Google/Firebase (auth/network-request-failed). Vui lòng kiểm tra kết nối mạng, tắt tiện ích chặn quảng cáo/VPN rồi thử lại.',
      action: null,
      suggestRedirect: false,
    };
  }

  if (code === 'auth/web-storage-unsupported') {
    return {
      message:
        'Trình duyệt đang chặn cookie hoặc bộ nhớ cục bộ (auth/web-storage-unsupported). Vui lòng bật cookie bên thứ ba hoặc mở trên trình duyệt thông thường (không dùng ẩn danh).',
      action: null,
      suggestRedirect: false,
    };
  }

  if (code === 'auth/operation-not-supported-in-this-environment') {
    return {
      message:
        'Trình duyệt hiện tại không hỗ trợ đăng nhập qua cửa sổ bật lên (auth/operation-not-supported-in-this-environment). Vui lòng mở ứng dụng bằng Chrome, Edge hoặc Safari.',
      action: null,
      suggestRedirect: !inIframe,
    };
  }

  if (code === 'auth/internal-error') {
    return {
      message:
        'Không thể mở hoặc hoàn tất cửa sổ đăng nhập Google (auth/internal-error). Thường do chặn cookie bên thứ ba, chặn quảng cáo hoặc mở trong trình duyệt nhúng — hãy thử mở ứng dụng ở tab Chrome/Edge mới.',
      action: null,
      suggestRedirect: !inIframe,
    };
  }

  if (code === 'auth/too-many-requests') {
    return {
      message: 'Bạn đã thử đăng nhập quá nhiều lần liên tiếp. Vui lòng đợi vài phút rồi thử lại.',
      action: null,
      suggestRedirect: false,
    };
  }

  if (code === 'auth/user-disabled') {
    return {
      message: 'Tài khoản Google này đang bị vô hiệu hóa trên hệ thống Firebase.',
      action: null,
      suggestRedirect: false,
    };
  }

  if (code === 'auth/account-exists-with-different-credential') {
    return {
      message: 'Email này đã được đăng ký bằng phương thức đăng nhập khác.',
      action: null,
      suggestRedirect: false,
    };
  }

  const detail = code || (rawMessage ? rawMessage.slice(0, 120) : '');
  return {
    message: detail
      ? `Đăng nhập Google không thành công (${detail}). Vui lòng thử lại.`
      : 'Đăng nhập Google không thành công. Vui lòng thử lại.',
    action: null,
    suggestRedirect: !inIframe,
  };
}

export const FirebaseProvider: React.FC<{ children: React.ReactNode }> = ({ children }) => {
  const [user, setUser] = useState<User | null>(null);
  const [authReady, setAuthReady] = useState(false);
  const [profileReady, setProfileReady] = useState(false);
  const [permissionReady, setPermissionReady] = useState(false);
  const [subAccountPermission, setSubAccountPermission] = useState<SubAccountPermission | null>(null);
  const [authBusy, setAuthBusy] = useState(false);
  const [authError, setAuthError] = useState<string | null>(null);
  const [authErrorAction, setAuthErrorAction] = useState<AuthErrorAction | null>(null);
  const [canRetryWithRedirect, setCanRetryWithRedirect] = useState(false);

  const isSuperAdmin = Boolean(
    user &&
      user.emailVerified &&
      typeof user.email === 'string' &&
      user.email.trim().toLowerCase() === SUPER_ADMIN_EMAIL
  );

  const loadPermissionForUser = useCallback(async (targetUser: User | null) => {
    if (!targetUser || !targetUser.emailVerified || !targetUser.email) {
      setSubAccountPermission(null);
      setPermissionReady(true);
      return;
    }

    const normalizedEmail = targetUser.email.trim().toLowerCase();
    if (normalizedEmail === SUPER_ADMIN_EMAIL) {
      setSubAccountPermission(null);
      setPermissionReady(true);
      return;
    }

    try {
      const perm = await fetchMySubAccountPermission(normalizedEmail);
      setSubAccountPermission(perm);
    } catch {
      setSubAccountPermission(null);
    } finally {
      setPermissionReady(true);
    }
  }, []);

  useEffect(() => {
    let active = true;

    // Complete redirect sign-in if the user used the top-level redirect fallback
    void getRedirectResult(auth, browserPopupRedirectResolver).catch((err) => {
      if (!active) return;
      const mapped = mapGoogleAuthError(err);
      if (mapped.message) {
        setAuthError(mapped.message);
        setAuthErrorAction(mapped.action);
        setCanRetryWithRedirect(false);
      }
    });

    const unsubscribe = onAuthStateChanged(auth, async (nextUser) => {
      if (!active) return;
      setUser(nextUser);
      setProfileReady(false);
      setPermissionReady(false);
      setSubAccountPermission(null);
      setAuthReady(true);

      if (nextUser) {
        try {
          await ensureUserProfile(nextUser);
          if (active) {
            setProfileReady(true);
            setAuthError(null);
            setAuthErrorAction(null);
            setCanRetryWithRedirect(false);
          }
        } catch (err) {
          if (!active) return;
          const rawMsg = err instanceof Error ? err.message : String(err);
          if (rawMsg.includes('Quota exceeded')) {
            setAuthError(
              'Đã vượt hạn mức Firestore miễn phí trong ngày (sẽ tự đặt lại vào ngày hôm sau).'
            );
          } else {
            setAuthError('Không thể khởi tạo hồ sơ tài khoản trên Firebase. Vui lòng thử lại.');
          }
        }

        if (active) {
          await loadPermissionForUser(nextUser);
        }
      } else {
        setPermissionReady(true);
      }
    });

    return () => {
      active = false;
      unsubscribe();
    };
  }, [loadPermissionForUser]);

  const refreshPermission = useCallback(async () => {
    setPermissionReady(false);
    await loadPermissionForUser(user);
  }, [loadPermissionForUser, user]);

  const signInWithGoogle = useCallback(async () => {
    setAuthError(null);
    setAuthErrorAction(null);
    setCanRetryWithRedirect(false);
    setAuthBusy(true);
    try {
      await signInWithPopup(auth, googleProvider, browserPopupRedirectResolver);
    } catch (err) {
      const mapped = mapGoogleAuthError(err);
      if (mapped.message) {
        setAuthError(mapped.message);
        setAuthErrorAction(mapped.action);
        setCanRetryWithRedirect(mapped.suggestRedirect);
      }
    } finally {
      setAuthBusy(false);
    }
  }, []);

  const signInWithGoogleRedirect = useCallback(async () => {
    setAuthError(null);
    setAuthErrorAction(null);
    setCanRetryWithRedirect(false);
    setAuthBusy(true);
    try {
      await signInWithRedirect(auth, googleProvider, browserPopupRedirectResolver);
    } catch (err) {
      const mapped = mapGoogleAuthError(err);
      if (mapped.message) {
        setAuthError(mapped.message);
        setAuthErrorAction(mapped.action);
      }
      setAuthBusy(false);
    }
  }, []);

  const signOutUser = useCallback(async () => {
    setAuthError(null);
    setAuthErrorAction(null);
    setCanRetryWithRedirect(false);
    setAuthBusy(true);
    try {
      await signOut(auth);
      setProfileReady(false);
      setSubAccountPermission(null);
      setPermissionReady(true);
    } catch {
      setAuthError('Không thể đăng xuất lúc này. Vui lòng thử lại.');
    } finally {
      setAuthBusy(false);
    }
  }, []);

  const clearAuthError = useCallback(() => {
    setAuthError(null);
    setAuthErrorAction(null);
    setCanRetryWithRedirect(false);
  }, []);

  return (
    <FirebaseAuthContext.Provider
      value={{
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
      }}
    >
      {children}
    </FirebaseAuthContext.Provider>
  );
};

export function useFirebaseAuth(): FirebaseAuthContextValue {
  const ctx = useContext(FirebaseAuthContext);
  if (!ctx) {
    throw new Error('useFirebaseAuth must be used within a FirebaseProvider');
  }
  return ctx;
}

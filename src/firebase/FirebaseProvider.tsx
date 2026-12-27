import React, { createContext, useCallback, useContext, useEffect, useState } from 'react';
import { onAuthStateChanged, signInWithPopup, signOut, type User } from 'firebase/auth';
import { SUPER_ADMIN_EMAIL, type SubAccountPermission } from '../types/dossier';
import { fetchMySubAccountPermission } from './adminService';
import { auth, googleProvider } from './config';
import { ensureUserProfile } from './dossierService';

interface FirebaseAuthContextValue {
  user: User | null;
  authReady: boolean;
  profileReady: boolean;
  permissionReady: boolean;
  isSuperAdmin: boolean;
  subAccountPermission: SubAccountPermission | null;
  authBusy: boolean;
  authError: string | null;
  signInWithGoogle: () => Promise<void>;
  signOutUser: () => Promise<void>;
  refreshPermission: () => Promise<void>;
  clearAuthError: () => void;
}

const FirebaseAuthContext = createContext<FirebaseAuthContextValue | null>(null);

export const FirebaseProvider: React.FC<{ children: React.ReactNode }> = ({ children }) => {
  const [user, setUser] = useState<User | null>(null);
  const [authReady, setAuthReady] = useState(false);
  const [profileReady, setProfileReady] = useState(false);
  const [permissionReady, setPermissionReady] = useState(false);
  const [subAccountPermission, setSubAccountPermission] = useState<SubAccountPermission | null>(null);
  const [authBusy, setAuthBusy] = useState(false);
  const [authError, setAuthError] = useState<string | null>(null);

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
    setAuthBusy(true);
    try {
      await signInWithPopup(auth, googleProvider);
    } catch (err) {
      const code =
        typeof err === 'object' && err !== null && 'code' in err
          ? String((err as { code?: unknown }).code)
          : '';
      if (code === 'auth/popup-closed-by-user' || code === 'auth/cancelled-popup-request') {
        // User intentionally closed sign-in popup
      } else if (code === 'auth/popup-blocked') {
        setAuthError('Trình duyệt đang chặn cửa sổ đăng nhập Google. Vui lòng cho phép popup.');
      } else {
        setAuthError('Đăng nhập Google không thành công. Vui lòng thử lại.');
      }
    } finally {
      setAuthBusy(false);
    }
  }, []);

  const signOutUser = useCallback(async () => {
    setAuthError(null);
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

  const clearAuthError = useCallback(() => setAuthError(null), []);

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
        signInWithGoogle,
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

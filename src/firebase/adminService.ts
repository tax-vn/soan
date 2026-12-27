import {
  collection,
  deleteDoc,
  doc,
  getDoc,
  getDocs,
  limit,
  query,
  serverTimestamp,
  setDoc,
  updateDoc,
  type Timestamp,
} from 'firebase/firestore';
import type { SubAccountPermission, TheLoaiHoSo } from '../types/dossier';
import { SUPER_ADMIN_EMAIL } from '../types/dossier';
import { db, handleFirestoreError, OperationType } from './config';

const ALLOWED_CATEGORIES = new Set<TheLoaiHoSo>([
  'SO_TAI_CHINH',
  'BAO_HIEM_XA_HOI',
  'CO_QUAN_THUE',
]);

/**
 * Converts an email address into a deterministic Firestore document ID
 * matching firestore.rules myAccountKey():
 *   request.auth.token.email.lower().replace('[^a-z0-9_\\-]', '_')
 */
export function emailToAccountKey(email: string): string {
  return email
    .trim()
    .toLowerCase()
    .replace(/[^a-z0-9_-]/g, '_')
    .slice(0, 128);
}

function normalizeEmail(email: string): string {
  return email.trim().toLowerCase().slice(0, 254);
}

function tsToIso(val: unknown): string | undefined {
  if (!val) return undefined;
  if (typeof val === 'string') return val;
  if (typeof val === 'object' && 'toDate' in val && typeof (val as Timestamp).toDate === 'function') {
    return (val as Timestamp).toDate().toISOString();
  }
  return undefined;
}

function parseSubAccountDoc(id: string, data: Record<string, unknown>): SubAccountPermission {
  const rawCats = Array.isArray(data.allowedCategories) ? data.allowedCategories : [];
  const allowedCategories = rawCats.filter((c): c is TheLoaiHoSo =>
    typeof c === 'string' && ALLOWED_CATEGORIES.has(c as TheLoaiHoSo)
  );
  const allowedTemplateIds = Array.isArray(data.allowedTemplateIds)
    ? data.allowedTemplateIds.filter((t): t is string => typeof t === 'string')
    : [];

  return {
    id: typeof data.id === 'string' ? data.id : id,
    email: typeof data.email === 'string' ? data.email : '',
    displayName: typeof data.displayName === 'string' ? data.displayName : '',
    role: data.role === 'MANAGER' ? 'MANAGER' : 'SUB_USER',
    status: data.status === 'SUSPENDED' ? 'SUSPENDED' : 'ACTIVE',
    allowedCategories,
    allowAllInCategories: Boolean(data.allowAllInCategories),
    allowedTemplateIds,
    notes: typeof data.notes === 'string' ? data.notes : '',
    createdBy: typeof data.createdBy === 'string' ? data.createdBy : '',
    createdAt: tsToIso(data.createdAt),
    updatedAt: tsToIso(data.updatedAt),
  };
}

/**
 * Reads the currently signed-in user's own sub-account permission document.
 * Returns null if the user has not been assigned permissions by Super Admin.
 */
export async function fetchMySubAccountPermission(
  email: string
): Promise<SubAccountPermission | null> {
  const normalized = normalizeEmail(email);
  if (!normalized || normalized === SUPER_ADMIN_EMAIL) return null;

  const accountKey = emailToAccountKey(normalized);
  if (!accountKey) return null;

  const path = `sub_accounts/${accountKey}`;
  try {
    const snap = await getDoc(doc(db, 'sub_accounts', accountKey));
    if (!snap.exists()) return null;
    return parseSubAccountDoc(snap.id, snap.data() as Record<string, unknown>);
  } catch (error) {
    handleFirestoreError(error, OperationType.GET, path);
  }
}

/**
 * Super Admin only: Lists all configured sub-accounts (up to 200).
 */
export async function fetchAllSubAccounts(): Promise<SubAccountPermission[]> {
  const path = 'sub_accounts';
  try {
    const q = query(collection(db, 'sub_accounts'), limit(200));
    const snap = await getDocs(q);
    const items = snap.docs.map((d) =>
      parseSubAccountDoc(d.id, d.data() as Record<string, unknown>)
    );
    return items.sort((a, b) => a.email.localeCompare(b.email));
  } catch (error) {
    handleFirestoreError(error, OperationType.LIST, path);
  }
}

export interface SaveSubAccountInput {
  email: string;
  displayName: string;
  role: 'SUB_USER' | 'MANAGER';
  status: 'ACTIVE' | 'SUSPENDED';
  allowedCategories: TheLoaiHoSo[];
  allowAllInCategories: boolean;
  allowedTemplateIds: string[];
  notes: string;
}

/**
 * Super Admin only: Creates or updates a sub-account permission record in Firestore.
 */
export async function saveSubAccountPermission(
  adminUid: string,
  input: SaveSubAccountInput
): Promise<SubAccountPermission> {
  const email = normalizeEmail(input.email);
  if (!email || !email.includes('@')) {
    throw new Error('Địa chỉ email tài khoản con không hợp lệ.');
  }
  if (email === SUPER_ADMIN_EMAIL) {
    throw new Error(
      `Tài khoản ${SUPER_ADMIN_EMAIL} đã là Quản trị tối cao (Super Admin), không cần thêm vào danh sách tài khoản con.`
    );
  }

  const accountId = emailToAccountKey(email);
  const path = `sub_accounts/${accountId}`;
  const ref = doc(db, 'sub_accounts', accountId);

  const sanitizedCategories = Array.from(
    new Set(input.allowedCategories.filter((c) => ALLOWED_CATEGORIES.has(c)))
  ).slice(0, 10);

  const sanitizedTemplateIds = Array.from(
    new Set(
      input.allowedTemplateIds
        .map((id) => id.trim())
        .filter((id) => id.length > 0 && id.length <= 128)
    )
  ).slice(0, 200);

  const mutableFields = {
    email,
    displayName: input.displayName.trim().slice(0, 120),
    role: input.role === 'MANAGER' ? ('MANAGER' as const) : ('SUB_USER' as const),
    status: input.status === 'SUSPENDED' ? ('SUSPENDED' as const) : ('ACTIVE' as const),
    allowedCategories: sanitizedCategories,
    allowAllInCategories: Boolean(input.allowAllInCategories),
    allowedTemplateIds: sanitizedTemplateIds,
    notes: input.notes.trim().slice(0, 500),
  };

  let exists = false;
  let existingCreatedBy = adminUid;
  let existingCreatedAt: string | undefined;

  try {
    const snap = await getDoc(ref);
    if (snap.exists()) {
      exists = true;
      const prev = snap.data() as Record<string, unknown>;
      if (typeof prev.createdBy === 'string') existingCreatedBy = prev.createdBy;
      existingCreatedAt = tsToIso(prev.createdAt);
    }
  } catch (error) {
    handleFirestoreError(error, OperationType.GET, path);
  }

  const nowIso = new Date().toISOString();

  if (exists) {
    try {
      await updateDoc(ref, {
        ...mutableFields,
        updatedAt: serverTimestamp(),
      });
    } catch (error) {
      handleFirestoreError(error, OperationType.UPDATE, path);
    }
  } else {
    try {
      await setDoc(ref, {
        id: accountId,
        ...mutableFields,
        createdBy: adminUid,
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp(),
      });
    } catch (error) {
      handleFirestoreError(error, OperationType.CREATE, path);
    }
  }

  return {
    id: accountId,
    ...mutableFields,
    createdBy: existingCreatedBy,
    createdAt: existingCreatedAt || nowIso,
    updatedAt: nowIso,
  };
}

/**
 * Super Admin only: Permanently removes a sub-account permission record.
 */
export async function deleteSubAccountPermission(accountId: string): Promise<void> {
  const safeId = accountId.replace(/[^a-zA-Z0-9_-]/g, '_').slice(0, 128);
  const path = `sub_accounts/${safeId}`;
  try {
    await deleteDoc(doc(db, 'sub_accounts', safeId));
  } catch (error) {
    handleFirestoreError(error, OperationType.DELETE, path);
  }
}

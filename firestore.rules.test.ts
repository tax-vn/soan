/**
 * Phase 0 Security Rules Specification Tests ("Dirty Dozen")
 * Covers /users, /users/{uid}/dossiers, /sub_accounts, /cloud_templates, and /cloud_templates/{id}/chunks.
 */

export interface DirtyDozenCase {
  id: number;
  name: string;
  collectionPath: string;
  operation: 'get' | 'list' | 'create' | 'update' | 'delete';
  actorEmail: string | null;
  emailVerified: boolean;
  expectedResult: 'PERMISSION_DENIED';
  enforcedByRule: string;
}

export const DIRTY_DOZEN_CASES: DirtyDozenCase[] = [
  {
    id: 1,
    name: 'Unauthenticated Read of Cloud Templates',
    collectionPath: '/cloud_templates/tpl_1',
    operation: 'get',
    actorEmail: null,
    emailVerified: false,
    expectedResult: 'PERMISSION_DENIED',
    enforcedByRule: 'Requires isSuperAdmin() or canSubAccountUseTemplate()',
  },
  {
    id: 2,
    name: 'Unverified Email Spoof of Super Admin',
    collectionPath: '/sub_accounts/staff_gmail_com',
    operation: 'create',
    actorEmail: 'thongbao.khaithue@gmail.com',
    emailVerified: false,
    expectedResult: 'PERMISSION_DENIED',
    enforcedByRule: 'isSuperAdmin() strictly requires request.auth.token.email_verified == true',
  },
  {
    id: 3,
    name: 'Sub-Account Self-Escalating Permissions',
    collectionPath: '/sub_accounts/staff_gmail_com',
    operation: 'update',
    actorEmail: 'staff@gmail.com',
    emailVerified: true,
    expectedResult: 'PERMISSION_DENIED',
    enforcedByRule: 'Only isSuperAdmin() may create, update, or delete /sub_accounts',
  },
  {
    id: 4,
    name: 'Sub-Account Listing All Sub-Accounts (PII Leak)',
    collectionPath: '/sub_accounts',
    operation: 'list',
    actorEmail: 'staff@gmail.com',
    emailVerified: true,
    expectedResult: 'PERMISSION_DENIED',
    enforcedByRule: 'allow list on /sub_accounts requires isSuperAdmin()',
  },
  {
    id: 5,
    name: 'Suspended Sub-Account Reading Cloud Template',
    collectionPath: '/cloud_templates/tpl_1',
    operation: 'get',
    actorEmail: 'suspended@gmail.com',
    emailVerified: true,
    expectedResult: 'PERMISSION_DENIED',
    enforcedByRule: 'hasActiveSubAccount() enforces status == ACTIVE',
  },
  {
    id: 6,
    name: 'Unauthorized Agency Category Access',
    collectionPath: '/cloud_templates/tpl_tax_1',
    operation: 'get',
    actorEmail: 'finance_only@gmail.com',
    emailVerified: true,
    expectedResult: 'PERMISSION_DENIED',
    enforcedByRule: 'canSubAccountUseTemplate() requires tplData.the_loai in mySubAccount().allowedCategories',
  },
  {
    id: 7,
    name: 'Unauthorized Granular Template Chunk Download',
    collectionPath: '/cloud_templates/tpl_restricted/chunks/chunk_0',
    operation: 'get',
    actorEmail: 'limited_staff@gmail.com',
    emailVerified: true,
    expectedResult: 'PERMISSION_DENIED',
    enforcedByRule: 'Master Gate checks allowAllInCategories == true || tplData.id in allowedTemplateIds',
  },
  {
    id: 8,
    name: 'Sub-Account Mutating Cloud Template',
    collectionPath: '/cloud_templates/tpl_1',
    operation: 'delete',
    actorEmail: 'staff@gmail.com',
    emailVerified: true,
    expectedResult: 'PERMISSION_DENIED',
    enforcedByRule: 'Only isSuperAdmin() can write /cloud_templates',
  },
  {
    id: 9,
    name: 'Orphaned Chunk Write Without Parent Template',
    collectionPath: '/cloud_templates/missing_tpl/chunks/chunk_0',
    operation: 'create',
    actorEmail: 'thongbao.khaithue@gmail.com',
    emailVerified: true,
    expectedResult: 'PERMISSION_DENIED',
    enforcedByRule: 'parentTemplateExists(templateId) enforces Master Gate on chunk create',
  },
  {
    id: 10,
    name: 'Shadow Field Injection on Sub-Account Update',
    collectionPath: '/sub_accounts/staff_gmail_com',
    operation: 'update',
    actorEmail: 'thongbao.khaithue@gmail.com',
    emailVerified: true,
    expectedResult: 'PERMISSION_DENIED',
    enforcedByRule: 'isValidSubAccount() + affectedKeys().hasOnly(...) reject ghost keys',
  },
  {
    id: 11,
    name: 'Immutable Field Tampering on Cloud Template Update',
    collectionPath: '/cloud_templates/tpl_1',
    operation: 'update',
    actorEmail: 'thongbao.khaithue@gmail.com',
    emailVerified: true,
    expectedResult: 'PERMISSION_DENIED',
    enforcedByRule: 'uploadedBy, uploadedByEmail, id, and createdAt are immutable',
  },
  {
    id: 12,
    name: 'Oversized Chunk Payload or Invalid ID',
    collectionPath: '/cloud_templates/tpl_1/chunks/bad$id',
    operation: 'create',
    actorEmail: 'thongbao.khaithue@gmail.com',
    emailVerified: true,
    expectedResult: 'PERMISSION_DENIED',
    enforcedByRule: 'isValidId(chunkId) and data.data.size() <= 450000 block poisoning',
  },
];

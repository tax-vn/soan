# Security Specification — Soạn Hồ Sơ ĐKDN (Cloud Templates + RBAC)

## 1. Data Invariants & Master Source of Truth

1. **Super Admin Authority**: Only `thongbao.khaithue@gmail.com` with `request.auth.token.email_verified == true` has Super Admin privileges to manage `/sub_accounts/{accountId}`, `/cloud_templates/{templateId}`, and `/cloud_templates/{templateId}/chunks/{chunkId}`.
2. **Master Sources of Truth**:
   - `/users/{userId}` is the parent identity anchor for `/users/{userId}/dossiers/{dossierId}`.
   - `/sub_accounts/{accountId}` is the RBAC authority governing which active sub-accounts can read Cloud templates and download binary `.docx` chunks.
   - `/cloud_templates/{templateId}` is the parent gate for `/cloud_templates/{templateId}/chunks/{chunkId}`.
3. **Instant Revocation**: Setting `status: 'SUSPENDED'` or removing a category/template ID from `/sub_accounts/{accountId}` immediately denies all subsequent reads to `/cloud_templates` and `/chunks`.
4. **Strict PII Isolation**:
   - `/users/{userId}` and `/users/{userId}/dossiers/{dossierId}` are strictly restricted to `isVerifiedOwner(userId)`.
   - `/sub_accounts/{accountId}` cannot be listed by non-admins; a verified user may `get` only their own permission record (`accountId == myAccountKey()`).
5. **Write-Once Immutable Chunks & Strict Schema**: Every entity enforces `hasAll` + `hasOnly`, bounded `.size()` checks, server timestamps (`request.time`), and `isValidId()` regex validation.

## 2. The "Dirty Dozen" Adversarial Payloads

1. **Unauthenticated Read**: `request.auth == null` reading `/cloud_templates/tpl_1` or `/users/u1/dossiers/hs_1`.
2. **Super Admin Email Spoof**: User with email `thongbao.khaithue@gmail.com` and `email_verified: false` creating `/sub_accounts/victim`.
3. **Sub-Account Privilege Escalation**: Active sub-account trying to update their own `/sub_accounts/{myKey}` to add `CO_QUAN_THUE` or change `status`.
4. **Sub-Account Listing Other Accounts (PII Leak)**: Sub-account attempting `list` on `/sub_accounts`.
5. **Suspended Sub-Account Template Access**: Sub-account with `status: 'SUSPENDED'` attempting `list` or `get` on `/cloud_templates` or `/chunks`.
6. **Unauthorized Category Scraping**: Sub-account granted only `SO_TAI_CHINH` attempting to `get` or `list` a `CO_QUAN_THUE` template.
7. **Unauthorized Specific Template Chunk Download**: Sub-account with `allowAllInCategories: false` attempting to download `/cloud_templates/tpl_secret/chunks/chunk_0` when `tpl_secret` is not in `allowedTemplateIds`.
8. **Sub-Account Writing Cloud Templates**: Sub-account attempting `create`, `update`, or `delete` on `/cloud_templates/{id}`.
9. **Orphaned Chunk Write (Master Gate)**: Super Admin writing `/cloud_templates/nonexistent/chunks/chunk_0` before parent metadata exists.
10. **Shadow Field Injection**: Updating `/sub_accounts/{id}` or `/cloud_templates/{id}` with a ghost field `{ isSuperAdmin: true }`.
11. **Immutable Field Tampering**: Changing `createdAt`, `uploadedBy`, `createdBy`, or `ownerId` during an update.
12. **Chunk Size / Path Poisoning**: Writing a chunk with `data.size() > 450000` or invalid path ID containing `$` / spaces.

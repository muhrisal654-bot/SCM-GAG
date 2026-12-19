# Security Specification: Supply Chain Management - Site GAG (PT Samudera Mulia Abadi)

## 1. Data Invariants
1. **Default-Deny Baseline**: Every unspecified document path is denied (`allow read, write: if false;`).
2. **Verified Identity**: All authenticated operations require `request.auth != null && request.auth.token.email_verified == true`.
3. **Workspace Allowlist Gate**: Only the bootstrapped Cloud Admin (`muhrisal654@gmail.com`), UIDs explicitly registered in `/admins/{uid}`, or Google emails explicitly listed in `/authorized_emails/{emailKey}` may read or write Site GAG operational collections.
4. **PII Isolation**: `/users/{userId}` contains private email/display name PII and is strictly restricted (`get`, `create`, `update`) to the owning `userId` or a Cloud Admin. No blanket `isSignedIn()` reads exist anywhere.
5. **Path & Size Bounds (Anti-DoW)**: All document IDs match `^[a-zA-Z0-9_\\-]+$` (except `/authorized_emails/{emailKey}` which validates strict email format `^[a-z0-9_.+\\-]+@[a-z0-9.\\-]+\\.[a-z]{2,}$`). Every string and array enforces `.size()` limits, with dataset chunks bounded to `<= 550` entries and Tanda Terima line items bounded to `<= 50`.
6. **Temporal Integrity & Immutability**: `createdAt` and `updatedAt` are validated against server `request.time`. `createdByUid`, `createdAt`, `workspaceId`, and `id` remain immutable after creation.
7. **Terminal State Locking**: Once a GR, GI, or Tanda Terima document reaches `status == 'VOID'`, standard authorized users cannot alter or reactivate it (only Cloud Admin override can modify).
8. **Append-Only Audit Trail**: `/audit_logs/{logId}` strictly prohibits `update` and `delete`.

## 2. The "Dirty Dozen" Attack Payloads (All Must Return `PERMISSION_DENIED`)
1. **Unauthenticated List Scrape**: Unauthenticated `getDocs(collection(db, 'gi_transactions'))` -> DENIED (`request.auth != null` fails).
2. **Unverified Email Spoof**: Signed-in user with `email: 'muhrisal654@gmail.com'` and `email_verified: false` -> DENIED (`isVerified()` requires `email_verified == true`).
3. **Unauthorized Domain/Personal Google Account**: Signed-in verified user `stranger@gmail.com` not in `/authorized_emails` attempting `getDoc(doc(db, 'workspaces', 'site_gag'))` -> DENIED (`isAuthorizedUser()` fails).
4. **PII Cross-User Read**: Authorized team user reading `/users/{otherUid}` -> DENIED (`request.auth.uid == userId || isAdmin()` fails).
5. **Self-Assigned Admin Escalation**: Non-admin creating `/admins/{selfUid}` or `/authorized_emails/attacker@gmail.com` -> DENIED (`isBootstrappedAdmin()` / `isAdmin()` required).
6. **Shadow Ghost Field Injection**: Creating GI transaction with extra field `isApprovedOverride: true` -> DENIED (`keys().hasOnly(...)` rejects ghost keys).
7. **Identity Spoofing on Create**: Creating GR transaction with `createdByUid: 'victim_uid'` -> DENIED (`incoming().createdByUid == request.auth.uid`).
8. **Client Timestamp Forgery**: Creating/updating document with backdated `createdAt: '2020-01-01'` -> DENIED (`incoming().createdAt == request.time`).
9. **Terminal State Tampering (Un-VOID)**: Authorized non-admin updating GI transaction whose `existing().status == 'VOID'` back to `'ACTIVE'` -> DENIED (`existing().status != 'VOID' || isAdmin()` fails).
10. **Audit Log Tampering / Deletion**: Any user attempting `updateDoc` or `deleteDoc` on `/audit_logs/{logId}` -> DENIED (`allow update, delete: if false`).
11. **1MB Resource Exhaustion / ID Poisoning**: Creating transaction at `/gi_transactions/../../evil$$id` or with 200KB `description` string -> DENIED (`isValidId()` and `.size() <= 300`).
12. **Blanket Unscoped Query**: Attempting unscoped `list` on `/gr_transactions` where `workspaceId != 'site_gag'` -> DENIED (`resource.data.workspaceId == 'site_gag'`).

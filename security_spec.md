# Security Specification — 3HC Trading Firestore Rules

## 1. Data Invariants
1. **Verified Identity**: Every authenticated read/write requires `request.auth != null && request.auth.token.email_verified == true`.
2. **Admin Source of Truth**: Only the bootstrapped verified admin (`imjes24@gmail.com`) or a UID present in `/admins/{uid}` has admin privileges. Custom client claims are never trusted.
3. **No Self-Assigned Roles**: Users cannot create or update their own `role` field on `/users/{uid}` to elevate privileges.
4. **PII Isolation**: `/users/{uid}`, `/employees/{empId}`, `/attendance/{attId}`, `/leaveRequests/{leaveId}`, `/loans/{loanId}`, and `/payroll/{payrollId}` restrict reads to the record owner (`email` / `ownerId`) or authorized HR/Finance/Admin staff.
5. **Relational Integrity**: `/forumPosts/{postId}` requires an existing parent `/forumThreads/{threadId}` on creation.
6. **Immutable Ownership & Timestamps**: `ownerId` and `createdAt` cannot change on updates; `createdAt` / `updatedAt` must equal `request.time`.
7. **Terminal State Locking**: Leave requests in `Approved` or `Rejected` state cannot be mutated by non-admin users.
8. **No Shadow Fields / Bounded Payloads**: Every write validates exact required/allowed keys via `hasAll` / `hasOnly`, string `.size()` bounds, regex IDs (`^[a-zA-Z0-9_\-]+$`), and bounded `items` list (`<= 50`) on sales.
9. **Append-Only Audit Log**: `/auditLog/{auditId}` forbids updates and deletes entirely.

## 2. Dirty Dozen Attack Payloads (Expected: PERMISSION_DENIED)
1. Unauthenticated read of `/employees/EMP001`.
2. Authenticated user with `email_verified: false` spoofing `imjes24@gmail.com` reading `/admins/spoof`.
3. Regular employee creating `/users/{ownUid}` with `role: "admin"`.
4. Regular employee updating own `/users/{ownUid}` with `affectedKeys` containing `role`.
5. Non-owner employee reading another employee's `/payroll/PR001`.
6. Shadow field injection: creating `/products/PRD999` with extra field `isAdmin: true`.
7. Value poisoning: updating `/products/PRD001` `stock` with a string `"unlimited"`.
8. Oversized ID poisoning: creating `/expenses/{150-char-id}`.
9. Orphaned forum reply: creating `/forumPosts/FP999` pointing to non-existent `threadId: "MISSING"`.
10. Client-forged timestamp: creating `/announcements/AN999` with `createdAt` set in the past instead of `request.time`.
11. Terminal state bypass: employee modifying a `leaveRequests/LV003` whose status is already `Approved`.
12. Audit log tampering: any user (even admin) attempting `update` or `delete` on `/auditLog/AU001`.

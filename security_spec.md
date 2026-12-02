# Security Specification — MY BRANCH Firestore Rules

## 1. Data Invariants
1. **Default Deny**: Unauthenticated or unverified users cannot read or write any collection.
2. **Branch Membership Gate**: Only verified users (`request.auth.token.email_verified == true`) who are either an Admin (`aing.kumah4@gmail.com` or listed in `/admins/{uid}`) or an active `/approvedMembers/{uid}` can read `branchConfig/main`, `branchSheets/{sheetId}`, or `admState/checklist`. Active `MSA` / `FSA` / `MSA/FSA` approved members are treated as branch manager delegates (`isMsaFsaDelegate()`).
3. **Manager & Delegate Branch Operations + Primary Owner Lock**: Admins and active `MSA`/`FSA`/`MSA/FSA` delegates can create/update `branchConfig`, manage `branchSheets`, update `accessCodeIndex` and non-owner `staffDirectory`/`staffLoginIndex`/`approvedMembers`/`accessRequests`/`staffMissions`/`staffTargets`/`completionLogs`. Primary ownership (`admins/{uid}`, `isOwner == true` records, `aing.kumah4@gmail.com`, and `branchAccess.ownerEmailHash`) remains strictly locked to `aing.kumah4@gmail.com`.
4. **No Self-Privilege Escalation**: Staff creating an `accessRequests/{uid}` document MUST have `status == 'PENDING'`, `uid == request.auth.uid`, and `email == request.auth.token.email`.
5. **No Blanket List Scraping**: `branchConfig`, `branchSheets`, `admState`, and `admins` prohibit `list`. `approvedMembers`, `accessRequests`, and `completionLogs` enforce `resource.data` ownership/adminEmail checks on `list` without `get()`/`exists()` calls.
6. **Temporal & Structural Integrity**: Every create validates `createdAt == request.time`, strict `keys().hasAll(...)` + `keys().hasOnly(...)`, string `.size()` bounds, and ID regex `^[a-zA-Z0-9_\-]+$`.

## 2. The "Dirty Dozen" Adversarial Payloads (Must Return PERMISSION_DENIED)
1. Unauthenticated read of `/branchConfig/main` -> DENIED.
2. Unverified email (`email_verified: false`) attempting write on `/accessRequests/{uid}` -> DENIED.
3. Staff creating `/accessRequests/{uid}` with `"status": "APPROVED"` (State Shortcutting) -> DENIED.
4. Staff creating `/accessRequests/{otherUid}` with `"uid": "otherUid"` (Identity Spoofing) -> DENIED.
5. Staff adding ghost field `"isAdmin": true` to `/accessRequests/{uid}` (Shadow Update) -> DENIED.
6. Staff writing `/branchSheets/BULANAN` to overwrite branch reports -> DENIED.
7. Non-admin updating `/approvedMembers/{uid}` to set `"accessMode": "FULL"` -> DENIED.
8. Non-admin reading `/approvedMembers/{otherUid}` (PII Leak) -> DENIED.
9. Non-admin running unrestricted list query on `/completionLogs` without `createdByUid == auth.uid` -> DENIED.
10. Creating `/completionLogs/{logId}` with `"readByAdmin": true` or forged `createdAt` -> DENIED.
11. Resource poisoning with 200KB string in `name` or `docId` -> DENIED.
12. Deleting `/branchConfig/main` even as admin -> DENIED.

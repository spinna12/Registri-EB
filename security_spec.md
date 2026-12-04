# Security Specification (Phase 0 TDD)

## 1. Data Invariants
1. **Authenticated & Verified Access Only**: Every read and write requires `request.auth != null && request.auth.token.email_verified == true`.
2. **Workspace Ownership & Shared Segreteria Boundary**: A workspace `/workspaces/{workspaceId}` can only be created with `workspaceId == request.auth.uid` and `ownerUid == request.auth.uid`. Only the owner or verified emails in `sharedEmails` (max 10) may read/write inside that workspace.
3. **Orphan Prevention (Master Gate)**: Operators, OperatorDrafts, and RecentRegisters cannot exist without an existing parent workspace and valid parent `ownerUid` + `sharedEmails`. Drafts and RecentRegisters require the referenced `operatorId` to exist under `/workspaces/{workspaceId}/operators/{operatorId}`.
4. **Immutable Ownership & Identity**: `ownerUid`, `ownerEmail`, `id`, `operatorId`, `section`, and `createdAt` cannot be modified after creation.
5. **Server Timestamps Only**: `createdAt` and `updatedAt` must equal `request.time`.
6. **Zero `get()`/`exists()` in `allow list`**: Every `allow list` evaluates `resource.data` directly (`ownerUid` / `sharedEmails`).

## 2. Adversarial "Dirty Dozen" Payloads (Must All Return PERMISSION_DENIED)
1. Unauthenticated read/write to `/workspaces/u1/operators/op1`.
2. Spoofed email (`email_verified == false`) attempting to access a shared workspace.
3. Stranger UID creating `/workspaces/victimUid` with `ownerUid: "victimUid"`.
4. Shadow field injection (`isAdmin: true`) in workspace/operator/draft/recentRegister create or update.
5. Client-forged `createdAt` / `updatedAt` timestamp instead of `request.time`.
6. Non-owner (`sharedEmails` colleague) attempting to modify `sharedEmails` or delete the workspace.
7. Creating an `OperatorDraft` or `RecentRegister` referencing a nonexistent `operatorId`.
8. Changing `operatorId` or `section` during an update of `OperatorDraft` or `RecentRegister`.
9. Injecting oversized ID (>128 chars) or special path characters (`../`) into document IDs.
10. Injecting oversized operator name (>50 chars) or title (>300 chars).
11. Unconstrained `list` query on `/workspaces/{wsId}/recentRegisters` by a user who is neither `ownerUid` nor in `sharedEmails`.
12. Creating `sharedEmails` with >10 entries or non-string items.

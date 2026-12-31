# Security Specification — SheetCraft Live Sync

## Data Invariants
1. Default-deny catch-all blocks all unmatched paths.
2. Only verified signed-in users (`request.auth != null && request.auth.token.email_verified == true`) can read or write cloud workbooks and rows.
3. Workbooks default to `shareMode: 'private'`, restricting reads and writes strictly to `ownerId == request.auth.uid`.
4. `list` queries on `/workbooks` are enforced server-side to `resource.data.ownerId == request.auth.uid` so no user can enumerate other users' workbooks.
5. Only the workbook owner can update metadata, sharing settings, theme, charts, rules, or delete the workbook.
6. Every `/workbooks/{workbookId}/rows/{rowId}` operation validates the parent workbook via `get()` (Master Gate):
   - Read/list requires parent `ownerId == request.auth.uid` or parent `shareMode in ['link_view', 'link_edit']`.
   - Create/update/delete requires parent `ownerId == request.auth.uid` or parent `shareMode == 'link_edit'`.
7. Row `ownerId` must always match parent workbook `ownerId` and remain immutable.
8. `createdAt` and `updatedAt` must always equal `request.time`.
9. `updatedByUid` must always equal `request.auth.uid`.
10. All IDs match `^[a-zA-Z0-9_\-]+$` (max 128 chars) and all strings/lists enforce explicit max bounds.

## Dirty Dozen Adversarial Payloads (All Expected: PERMISSION_DENIED)
1. Unauthenticated read of `/workbooks/wb-1`.
2. Unverified email (`email_verified: false`) creating a workbook.
3. Spoofed `ownerId` (user A creating a workbook with `ownerId: 'user-b'`).
4. Shadow/ghost field injection (`isAdmin: true`) on workbook create or update.
5. Blanket list query on `/workbooks` without `where('ownerId', '==', uid)`.
6. Non-owner reading a `private` workbook or its rows.
7. `link_view` user attempting to update or delete a row in `/workbooks/wb-1/rows/row-1`.
8. `link_edit` user attempting to change workbook `shareMode` or delete the workbook.
9. Row update mutating immutable `ownerId` or `createdAt`.
10. Client-forged `updatedAt` timestamp (not equal to `request.time`).
11. Poisoned 200-char document ID containing spaces/symbols (`bad id!`).
12. Value poisoning: setting `cells` to a string instead of a list, or exceeding 80 items.

# Firestore Security Specification (`security_spec.md`)

## 1. Data Invariants

1. **User Isolation**: Every Master dataset, binary file slice, and QC configuration lives strictly under `/users/{userId}/...` and is readable/writable solely by the verified owner (`request.auth.uid == userId && request.auth.token.email_verified == true`).
2. **No Cross-Tenant Enumeration**: `list` on `/users` is strictly denied (`if false`). Subcollection `list` rules require `resource.data.ownerId == request.auth.uid`.
3. **Strict Schema Enforcement**: Every `create` and `update` validates exact required and allowed keys (`keys().hasAll(...) && keys().hasOnly(...)`) plus strict string length bounds, numeric ranges, and regex ID guards (`^[a-zA-Z0-9_\-]+$`).
4. **Immutable Ownership & Temporal Integrity**: `ownerId` and `createdAt` cannot be modified after creation; `createdAt`/`updatedAt` must equal `request.time`.
5. **Bounded Arrays & Payloads**: `masterChunks.records` is bounded to `1..450` map entries; `masterFileChunks.dataBase64` is bounded to `<= 700,000` chars so documents remain safely below Firestore's 1 MiB ceiling.
6. **Owner-Only Team Password Metadata**: `/users/{userId}/teamAccess/passcode` stores only a salted scrypt hash (`salt` 32 hex chars, `hash` 128 hex chars) and is readable/writable strictly by the verified owner Gmail (`isOwner(userId) && isOwnerAdmin()`).

## 2. Dirty Dozen Adversarial Payloads (Must Return `PERMISSION_DENIED`)

1. **Unauthenticated Read/Write**: Read or write `/users/u1/masterMeta/active` with `request.auth == null`.
2. **Unverified Email Spoof**: Write `/users/u1/settings/qcConfig` with `email_verified: false`.
3. **Cross-User Access**: Authenticated user `u2` attempts `get` or `list` on `/users/u1/masterChunks`.
4. **User Enumeration**: Authenticated user attempts `list` on `/users`.
5. **Shadow Ghost Field Injection**: Write `masterMeta/active` with extra field `isAdmin: true`.
6. **Owner Spoofing**: User `u1` attempts `create` on `/users/u1/masterChunks/c1` with `ownerId: "u2"`.
7. **ID Poisoning**: Attempt `create` with a 200-char document ID or invalid characters (`../etc`).
8. **Timestamp Tampering**: Attempt `create` on `masterChunks` with client-forged `createdAt` != `request.time`.
9. **Immutable Field Mutation**: Attempt `update` on `/users/u1` changing `uid` or `createdAt`.
10. **Array Exhaustion (Denial of Wallet)**: Attempt `create` on `masterChunks` with `records.size() > 450` or empty `records: []`.
11. **Type Poisoning on Update**: Attempt `update` on `settings/qcConfig` passing string `"50"` for `lowQuantityThreshold`.
12. **Blanket Unscoped Query**: Attempt `list` on `/users/u1/masterChunks` without matching `ownerId == request.auth.uid` constraint or as non-owner.

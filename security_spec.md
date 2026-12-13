# Firestore Security Specification (`security_spec.md`)

## 1. Data Invariants
1. **Default-Deny Baseline:** Every path not explicitly matched is denied (`allow read, write: if false`).
2. **Identity & Email Verification:** No unauthenticated or unverified-email user may create, read, list, update, or delete `/documents/{docId}`.
3. **Owner Isolation (PII Protection):** `userEmail` and document contents belong exclusively to `ownerId == request.auth.uid`. Blanket signed-in `get` or `list` is prohibited.
4. **ASCII-Safe Resource IDs:** Every `{docId}` must match `^[a-zA-Z0-9_\-]+$` with length `1..128`, and `data.id == docId` must hold on all writes. Non-ASCII IDs (e.g. `word_فضيلة`) or path traversal / oversized IDs are rejected.
5. **Immutable Identity & Creation Metadata:** `id`, `ownerId`, `userEmail`, and `createdAt` are immutable after creation (`create` enforces `createdAt == request.time`, `update` enforces `incoming().field == existing().field`).
6. **Strict Schema & Action-Based Updates:** Every `create` enforces exact required & allowed keys (`keys().hasAll` + `keys().hasOnly`), bounded string/map sizes, and `updatedAt == request.time`. Every `update` validates `isValidDocument(incoming(), docId)` and restricts mutations strictly to allowed action field sets (`title`+`updatedAt` rename, or document sync fields).

## 2. The "Dirty Dozen" Attack Payloads
1. **Unauthenticated Write (`auth = null`):** Attempt to create `documents/word_test` with `ownerId: "attacker"`. Expected: `PERMISSION_DENIED`.
2. **Non-ASCII / Space Document ID (`word_فضيلة`):** Authenticated user tries creating `documents/word_فضيلة`. Expected: `PERMISSION_DENIED` (`isValidId` rejects non-ASCII).
3. **Oversized ID Poisoning (150-char docId):** Authenticated user writes a 150-char ID. Expected: `PERMISSION_DENIED`.
4. **Owner Spoofing on Create:** User `alice` tries to create `documents/doc_1` with `ownerId: "bob"`. Expected: `PERMISSION_DENIED`.
5. **Unverified Email Write:** User `alice` with `email_verified: false` tries to create `documents/doc_1`. Expected: `PERMISSION_DENIED`.
6. **Shadow Field Injection on Create:** User `alice` adds ghost field `isAdmin: true` in `documents/doc_1`. Expected: `PERMISSION_DENIED` (`keys().hasOnly` fails).
7. **Timestamp Forgery on Create:** User `alice` supplies a client-backdated `createdAt` timestamp instead of `serverTimestamp()` (`request.time`). Expected: `PERMISSION_DENIED`.
8. **Invalid `mode` Enum:** User `alice` writes `mode: "admin_shell"`. Expected: `PERMISSION_DENIED`.
9. **Cross-User Read (`get`):** User `bob` reads `documents/alice_doc_1`. Expected: `PERMISSION_DENIED`.
10. **Unscoped Collection Scrape (`list`):** User `bob` runs `getDocs(collection(db, "documents"))` without `where("ownerId", "==", "bob")`. Expected: `PERMISSION_DENIED`.
11. **Immutable `ownerId` / `createdAt` Tampering on Update:** User `alice` updates `documents/alice_doc_1` changing `ownerId` to `"bob"` or modifying `createdAt`. Expected: `PERMISSION_DENIED`.
12. **Value Type Poisoning / Unlisted Update Field:** User `alice` updates `documents/alice_doc_1` setting `title: 12345` (non-string) or injecting `extraField: "x"`. Expected: `PERMISSION_DENIED`.

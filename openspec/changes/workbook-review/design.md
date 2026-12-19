## Document and host records

Use ECMA-376 Part 1, 18.7.6 for `x:comments` (`CT_Comments`), 18.7.3 for `x:comment` (`CT_Comment`) and 18.7.1 for `x:author` (`ST_Xstring`). Preserve rich text, relationships, display anchors and unknown extensions. Keep document notes distinct from host discussions, notifications, assignments and review decisions. Never flatten a thread into a legacy comment or invent an author. Preserve unsupported thread parts verbatim until the format and identity mapping have evidence.

## Review workflow

- Add, edit, hide, show and delete notes through typed operations. Preserve unaffected author indices and related shapes. Handle movement, range copy, sorting, row deletion, worksheet rename, undo and redo with verified anchors. Keep a recoverable orphan state for detached host threads. Refuse ambiguous native edits.
- Support replies, resolution, reopen, assignment, filtering, search, unread state and navigation. Require explicit authorization before sending any external notification. Do not expose hidden source content in notices.
- Compare immutable revisions by sheet identity and cell position. Account for inserted rows, moved ranges, renamed sheets, formulas, styles, named ranges, table definitions, drawings and protection settings. Separate user edits from derived cache changes. Classify uncertain moves as unresolved.
- Show side-by-side changes, filters by scope, a summary and a paged detail view. Recheck both source permissions and current revision before accepting or rejecting changes. Apply accepted edits as one validated operation batch. Refuse partial acceptance that breaks dependencies.
- Keep host revision records outside the workbook. Restore an older version as a new authorized revision. Never overwrite intervening changes without explicit conflict resolution. Preserve old versions according to host retention.
- Sanitize text and links at the bounded input boundary. Limit authors, note length, thread depth and result pages. Keep author identities scoped to the authorized workspace. Do not use workbook authors as authentication.

## Local checks

Start with two notes by one author and one note by another. Edit only one and reopen. Check unchanged author identity, content and anchors. Move a row, delete its sheet, undo and verify thread handling. Compare versions with a changed formula and refreshed caches. Verify one user edit, separate derived changes and no false overwrite. Inject a stale approval, denied reviewer, protected target, oversized thread and untrusted link. Check keyboard navigation, focus restoration, both adapters, sparse difference work and safe saves.

## Ownership of existing records

Core owns note preview and verified anchor movement during ordinary structural edits. The review module adds authoring and discussions. Reuse the core movement operations. Keep existing `x:revisions` (`CT_Revisions`, ECMA-376 Part 1, 18.11.1.16) and related logs inert. Preserve them on safe saves. Never treat file authors or revision logs as authenticated review history.

## Shared allocation and decision journal

Use one host journal for transaction matching, partial invoices, change approvals, claim certificates and releases. Key each decision by authorized scope, operation ID and payload digest. Record the source IDs and versions, unit or currency, signed contributions, policy version, actor, reason and prior decision. Recheck permissions, locks, source versions and unallocated balances in one durable commit. Return the original receipt for an identical authorized retry. Refuse changed payloads and conflicting decisions. Reject an excessive allocation in full. Retain the requested amount and excess for separate review. Never turn an overrun into an automatic partial approval. Post corrections as linked decisions. Apply approved workbook projections through typed edits with revision checks and replay protection. If delivery fails, mark the projection pending. Retry using the original receipt without approving twice.

## Start condition

This is a separate future change. Require a recorded hands-on core editing checkpoint before writing collaboration code. Verify input, composition, paste, clear, structural edits, formatting, formulas, undo, redo, save and reopen first. A server connection alone does not enable collaboration. Preserve a single writer per workbook.

## Synchronization

1. Authenticate a session, grant action-specific permissions and negotiate protocol and module versions. Give each participant an independent cursor, selection, viewport and draft. Keep presence outside the document tree.
2. Attach a writer token, participant identity, base revision, operation ID and client sequence to each batch. Order durable commits once. Detect duplicates and missing sequences. Resume from a retained revision or a new snapshot.
3. Transform only operations with proven reference mappings. Revalidate at the new revision. Rebase independent cells when safe. Surface same-cell conflicts with both permitted values. Never resolve a deleted target by writing to the next cell at that address.
4. Treat paste, sort, table resize, report changes and structural edits as atomic batches. Resolve overlapping edits, stale formula references, selection movement and composition conflicts explicitly. Require a short exclusive mutation lease for operations that lack a safe transformation. Keep the user's text available through refusal, disconnection and reconnection.
5. Undo only the requesting participant's accepted action. Rebase the inverse against intervening changes or refuse with a conflict. Never restore an old complete row over another participant's edits.
6. Coalesce calculation by committed revision. Use one canonical result layer. Share delivered projections only within identical authorization scopes. Late results cannot change a newer view. Persist no cursor, presence or draft in workbook parts.
7. Rate-limit presence separately from durable edits. Drop obsolete cursor updates under pressure. Expire disconnected presence. Retain acknowledged edits, bound unsent input and expose queue status. Detect replay gaps, failover and lost authorization. Fence the old writer and cancel revoked subscriptions.

## Local proof

Use two actual editor instances connected to real independent sessions. Test both adapter combinations. Commit separate cells, race the same cell, insert a row during formula entry, sort during paste and undo after a remote edit. Delay results, duplicate requests, partition the connection, restart the writer and revoke permissions. Assert convergence of authorized workbook state, identical saved results, correct conflicts and separate local selections. Run a slow reader alongside a busy writer. Verify bounded queues, recovery of acknowledged edits and no presence data in saved files.

## Why

Concurrent users need consistent edits, recoverable conflicts and clear ownership of pending changes.

## What Changes

- Reserve `@xlsx-editor.dev/pro/collaboration` under the EigenPal Pro License for presence and concurrent editing.
- Start implementation only after the hands-on core editing checkpoint.
- Use the existing server transaction, authorization, calculation and recovery path.

## Capabilities

### New Capabilities

- `workbook-collaboration`: concurrent input, reconciliation, presence, session recovery and user-specific undo.

### Modified Capabilities

None. Keep all existing preservation and refusal rules until the relevant replacement passes its checks.

## Impact

Follow the [package boundaries](../workbook-pro-modules/design.md) and [action checks](../workbook-action-performance/design.md). This plan adds no runtime support.

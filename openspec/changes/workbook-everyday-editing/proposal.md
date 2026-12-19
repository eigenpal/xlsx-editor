## Why

A user must be able to finish everyday work on a local workbook without a server or optional tools. Bulk edits must preserve formulas, hidden records, formatting and the ability to undo.

## What Changes

- Keep file handling, navigation, entry, clipboard, search, formatting, protection and page preview in core.
- Add a safe path for one-time delimited input and output.
- Extend existing commands in both adapters. Preserve current refusal rules for unsupported data.
- Use [table editing](../workbook-table-editing/design.md) for filters, structural metadata, validation and one-time cleanup.
- Use the [server](../server-workbook-calculation/design.md) for formula evaluation and work above the local budget.

## Capabilities

### New Capabilities

- `workbook-everyday-editing` covers standalone workflows, atomic bulk changes and safe file handling.

### Modified Capabilities

- `workbook-cell-editing` permits explicit protection management. Ordinary edits still preserve all protection metadata. Apply the [protection delta](specs/workbook-cell-editing/spec.md) after `workbook-structure-editing`.

## Impact

Keep existing core operations available. The [inventory](../workbook-pro-modules/features.md) lists the target workflows. Verify current evidence before adding a command. This plan adds no runtime support.

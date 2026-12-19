## Why

A host needs to provide authorized inputs, automate a workbook and deliver safe output. A file can contain hidden cells, cached source records and private metadata. Hiding a worksheet cannot restrict a download.

## What Changes

- Define a shared handoff for authorized snapshots, permissions, retained revisions and source changes.
- Extend the existing automation package by verified member. Keep its browser runtime free of calculation code.
- Plan paginated output in `@xlsx-editor.dev/xlsx-to-pdf`. Keep print preview and one-time delimited exchange in core.
- Apply the EigenPal Pro License to automation, server and paginated output. Keep their imports independent.

## Capabilities

### New Capabilities

- `workbook-host-integration` covers snapshot identity, automation boundaries, controlled exports and delivery evidence.

### Modified Capabilities

None. Retain the existing public object model and the server writer's edit contract.

## Impact

Host policy sets identity, retention, access, sharing, notifications, storage and deployment. Use [server calculation](../server-workbook-calculation/design.md) for connected work and [core editing](../workbook-everyday-editing/design.md) for local operations. This proposal adds no runtime support.

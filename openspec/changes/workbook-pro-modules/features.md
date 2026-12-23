# Workbook feature inventory

See [professional workflows](professional-workflows.md) for accounting and construction requirements.

Use the [implementation guide](execution.md) and [ordered tasks](sequence.md) for delivery. Use this list to plan work. The [support matrix](../../../docs/site/data/support-matrix.ts) is the source of current support claims. The [automation manifest](../../../packages/editor-api/compat/manifest.json) defines the tested automation subset. A preserved part does not establish preview, editing, calculation or refresh. A missing evidence row means unverified. It cannot establish that no partial implementation exists.

## Read the current limits

| User question | Evidence to inspect | Remaining work |
| --- | --- | --- |
| Can I edit a worksheet? | `editing.cell-values`, `editing.formulas`, `editing.undo-redo`, `editing.rows`, `editing.columns` | Keep current editing. Expand reference-aware edits, selection during formula entry, clipboard and worksheet operations. |
| Will a formula update after an edit? | `values.cached-formulas`, `values.stale-formulas`, `values.formula-evaluation` | Calculate on the server. Keep stored results distinct from current results. |
| Can I use a table or pivot table? | `save.tables`, `save.pivot-tables`, `refusals.structural` | Preserve parts today. Add typed table controls, pivot report editing and verified refresh. |
| Will a chart appear? | `drawings.charts`, `drawings.shapes`, `drawings.pictures` | Add chart preview, chart editing, grouped objects, shape text and advanced diagram layout. |
| Can I enforce data rules? | `editing.data-validation`, `save.data-validation`, `formatting.conditional-formatting`, `editing.sheet-protection` | Extend validation, formula rules, rule management and protection coverage. |
| Can I connect data? | `save.external-content`, `save.macro-enabled` | Keep stored content inert. Use authorized snapshots and explicit updates. |
| Can several people edit together? | `collaboration.sessions` | Complete the core editing checkpoint before concurrent sessions. |
| Can a host automate everything? | `editing.automation-api` and the manifest | Expand supported members and batch tests one capability at a time. |

## Core preview and everyday editing

These targets keep an ordinary workbook useful without an optional module. Each row requires a separate check for preservation, display, editing and reopening where applicable. [Everyday editing](../workbook-everyday-editing/tasks.md) owns the core rows and additional workflows below, with these shared responsibilities.

| Group | Task owner |
| --- | --- |
| Tables, data quality, filter visibility, metadata movement and cleanup | [Table editing](../workbook-table-editing/tasks.md) |
| Stored charts, diagrams, shapes, images and fallback display | [Drawing preview](../workbook-diagrams/tasks.md), sections 1 and 2 |
| Stored reports, report ownership and stale output | [Report preview](../workbook-pivot-tables/tasks.md), tasks 1.2 through 1.4 |
| Note preview and anchors | [Everyday editing](../workbook-everyday-editing/tasks.md) and [metadata movement](../workbook-table-editing/tasks.md) |
| Performance and bounded retention | [Action performance](../workbook-action-performance/tasks.md) |
| Connected edits, calculation and dependent views | [Server calculation](../server-workbook-calculation/tasks.md) |
| Authorized inputs, paginated output, automation and disclosure | [Host integration](../workbook-host-integration/tasks.md) |

### Everyday operations

| Area | Work to cover | Acceptance example |
| --- | --- | --- |
| File lifecycle | New blank workbook, open, templates, save, save a copy, recovery, autosave, conflict checks, read-only fallback | Failed save leaves the prior file and pending input intact |
| File variants | Transitional and Strict namespaces, macro-enabled workbooks, templates, unsupported binary and encrypted inputs | Identify unsupported inputs before mutation and preserve inert parts |
| Grid navigation | Mouse, keyboard, touch, multiple ranges, entire axes, used bounds, jump to address, name or special cells | Selecting a whole column never materializes the column |
| Window and view | Zoom, frozen and split panes, headings, gridlines, alternate views, direction, sheet order, hidden and very hidden sheets | A frozen header stays aligned through resize and zoom |
| Workbook organization | Create, copy, rename, reorder, color, hide, unhide and delete sheets, grouped sheet edits and cross-workbook copy | Update all verified references or refuse the whole operation |
| Entry | Multiline input, composition, autocomplete, fill handle, series, dates, custom lists, relative and absolute references | Copy a mixed reference across rows and columns and undo once |
| Formula editing | Reference picking, colored ranges, bracket matching, function hints, error location, name scope, formula display | Picking a range updates the draft without committing it |
| Clipboard | Cut, copy, paste, visible-only cells, values, formulas, formats, transpose, skip blanks, arithmetic paste, external text and tables | Paste into a protected region never writes a partial range |
| Search | Worksheet and workbook find, replacement, direction, case, wildcards, values, formulas and formats | Replace all changes only the authorized matches in one undo step |
| Names and links | Worksheet and workbook names, constants, dynamic names, duplicates, name management, internal and safe external links | A renamed worksheet updates local targets without opening them |
| Rows and columns | Insert, delete, move, fit, resize, hide, unhide, group, outline, subtotals and summary placement | Collapsing a group preserves independently hidden rows |
| Formatting | Fonts, theme, rich text runs, borders, alignment, rotation, wrapping, shrink, indentation, merged cells, styles and copy formatting | A partial rich-text edit preserves unrelated runs and extensions |
| Numbers and dates | Custom formats, fractions, currencies, negative values, scientific notation, regional display, both date systems and elapsed time | Save and reopen preserve the underlying serial and format |
| Tables and records | Headers, calculated columns, totals, table styles, resize, conversion, basic sort, filter menus and visible totals | Follow [table editing](../workbook-table-editing/design.md) |
| Data quality | Lists, validation, warnings, conditional formats, duplicate checks, rule order and error navigation | Invalid pasted input leaves existing data unchanged |
| Pictures and objects | Embedded images, anchors, shape previews, chart caches, diagram fallbacks, text boxes, alternative text and clipping | A workbook remains viewable without authoring modules |
| Page setup | Page size, orientation, margins, scaling, breaks, print areas, repeating titles, headers, footers, gridlines and print preview | Preview and exported pages share breaks and geometry |
| Accessibility | Keyboard-only actions, focus recovery, announced edits, cell coordinates, object descriptions, contrast and reduced motion | Navigate a filtered table without pointer input |
| International text | Shared messages, writing direction, complex scripts, text segmentation, date and number entry | Input, display, editing and save agree for mixed scripts |
| Protection | Locked cells, protected ranges, hidden formulas, restricted worksheet actions and workbook structure | Disabling a control never replaces enforcement at commit |
| Failure handling | Partial files, corrupt relationships, unsupported edits, large parts, resource limits and retry | Explain the affected object without discarding recoverable content |

## Optional modules under the EigenPal Pro License

| Module | Feature groups | First acceptance case |
| --- | --- | --- |
| [Diagrams](../workbook-diagrams/design.md) | Chart families, series, axes, linked titles, data labels, drawing groups, nodes, connectors, diagram layouts, miniature charts and chart sheets | Edit one shared chart, preserve the other and reopen both |
| [Pivot tables](../workbook-pivot-tables/design.md) | Fields, caches, grouping, filters, date intervals, multiple measures, calculated items, totals, drill-down, pivot charts and linked reports | Refresh two reports sharing a source without losing a filter |
| [Data preparation](../workbook-data-preparation/design.md) | Repeatable imports, typed conversions, cleanup, deduplication, joins, reshape, lineage, preview and schema changes | Reject an oversized join before output allocation |
| [Analysis](../workbook-analysis/design.md) | Scenarios, target search, constrained optimization, sensitivity tables, simulation, statistics and forecasts | Accept a verified target solution as one edit |
| [Formula auditing](../workbook-analysis/design.md) | Dependency navigation, selected paths, watches, cost analysis, consistency warnings and cycle diagnostics | Trace a cross-sheet error without evaluating an unused branch |
| [Dashboards](../workbook-dashboards/design.md) | Indicators, layouts, shared filters, linked reports, saved personal views and authorized drill paths | A late response never mixes totals from different requests |
| [Review](../workbook-review/design.md) | Note authoring, discussions, assignments, version differences, acceptance, rejection and restoration | Restore one reviewed change while preserving unrelated edits |
| [Collaboration](../workbook-collaboration/design.md) | Presence, participants, reconciliation, conflicts, offline drafts, reconnect and participant-specific undo | Two real sessions converge after a lost receipt |

## Server and host responsibilities

- [Calculation](../server-workbook-calculation/design.md) covers parsing, dependency updates, settings, cycles, arrays, spills, numerical work and stale results. Use the [function register](../server-workbook-calculation/function-register.md) and [additional cases](../server-workbook-calculation/functions.md).
- [Performance](../workbook-action-performance/design.md) covers action costs, visible work, cache ownership, CPU, memory, jobs and recovery. Run the [server acceptance matrix](../server-workbook-calculation/validation.md) under hard resource limits.
- Add explicit snapshots for authorized external workbooks, data connections, query results, regional data, linked fields and multidimensional sources. Separate relationships, measures, hierarchies, time calculations and access checks from pivot layout.
- Extend existing automation with ranges, names, tables, formulas, calculation, charts, reports, validation, filters, events and batch failures. Verify signatures, loaded properties, synchronization, supported modes, refusals and consumer types.
- Keep print-quality paginated export in the planned output package. Require the same visual evidence as client preview. Scope delimited export, safe quoting, formula injection prevention, image output and accessible alternatives independently.
- Leave identity, sharing, permissions, notifications, retention, version storage, audit records, encryption keys and deployment policy to the host. Worksheet protection alone grants no permission to view server data.
- Never execute embedded programs, macro sheets, external commands, native add-ins or arbitrary scripts. Preserve unsupported content. Never silently remove signatures, bypass protection or send automatic external requests.

## How to close a gap

For every row, identify supported operations and missing evidence separately. Record owner, scope, format clause or committed case, safe refusal, test fixture, expected result and resource budget. Require old-file preservation, successful edit, undo, redo, save, reopen, malformed input and a safe failure. Add visual evidence for rendering, both adapter checks for controls and server recovery for remote operations. Update individual support rows when verified. Never compute an overall compatibility percentage from this planning list.

## Additional core workflows

- Show existing notes and their display anchors. Move supported notes with structural edits even without review tools.
- Open delimited text once and export CSV or TSV safely. Check quoting, tabs, line endings and formula-like prefixes. Escape values beginning with `=`, `+`, `-`, `@`, tab or carriage return. Reopen exported data to verify safety.
- Split text into columns and remove duplicate rows once. Preview the selected columns, destination and retained row.
- Insert, edit, follow and remove hyperlinks. Sanitize external destinations and never open links automatically.
- Protect and unprotect authorized sheets and workbook structure. Manage protected ranges and supported password metadata. Refuse unsupported protection algorithms. Never use document protection as server authentication.
- Identify embedded controls and objects with inert placeholders. Preserve original data and never activate it. See ECMA-376 Part 1, 18.3.1.19, `x:control` (`CT_Control`), and 18.3.1.59, `x:oleObject` (`CT_OleObject`).
- Verify unsupported selector extensions, linked drawings, revision logs and digital signatures before changing their dependencies. Refuse an edit that would invalidate protected content without an explicit supported workflow.

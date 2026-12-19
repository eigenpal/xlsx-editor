## File safety comes first

Build synthetic files before adding commands. Record every original part, relationship and unsupported feature. Reuse the existing package reader and typed store. Never rewrite an unrelated part for convenience.

1. Classify the container and namespace before accepting edits. Exercise both supported and unfamiliar file variants. Preserve templates, macro parts, linked data, signatures, control placeholders and embedded objects without activation. Keep the source unchanged if editing would break a signature or require unsupported conversion. Identify encrypted or binary input before mutation. Report unsupported formats without guessing a conversion.
2. Create new workbooks with a valid initial sheet. Copy templates into a separate identity. Reset only designated inputs. Keep formulas, names, number formats, protection, dependencies and unknown content.
3. Stage each local save from a fixed revision. Check the destination version before replacement. A failed or conflicting save preserves the old bytes, the user's edits and the pending draft. Keep recovery copies separate. Restore only by explicit choice. Autosave needs host opt-in and a bounded retention policy. Never turn a disconnected session into a silent local fork.
4. Test no-op save, one edit, undo, redo, save a copy and reopen. Check part identity, relationships, schema and repair records. Refuse an unsupported mutation before changing the workbook or history. Keep safe unrelated operations available.

## Worksheet controls and display

- Support keyboard, pointer and touch navigation. Include multiple areas, complete rows and columns, used bounds and special cells. Navigate by address or defined name. Traverse sparse indexes. Never expand a selected rectangle into all possible cells.
- Preserve active pane, selection, zoom, headings, gridlines, frozen rows, split views, alternate views and direction. Keep independent panes aligned after resize. Announce addresses, hidden ranges, errors and refused actions once.
- Cover sheet order, tab color, copy, rename, visibility, grouped edits and deletion. Keep a visible sheet. Track references by sheet identity. Preserve local name scope, quoted names and internal links through movement. A cross-workbook copy must map formats, strings, names and relationships into the destination. Test a name collision and a missing external source. Refuse unresolved copies before allocating destination parts.
- Cover row and column size, fit, outline levels, subtotals and summary placement. Keep outline, manual and filter visibility independent where provable. Preserve ambiguity after reopening. Reuse [metadata movement](../workbook-table-editing/design.md) for notes, filters, rules and protected ranges.
- Cover style inheritance, themes, rich text, borders, alignment, rotation, wrapping, shrink, indentation and merged ranges. Verify partial edits preserve untouched text runs. Refuse merges that could discard nonempty cells or break ownership. Keep numeric storage separate from regional display. Include fractions, currencies, negatives, exponents, elapsed time and both date systems.
- Reuse the [drawing preview](../workbook-diagrams/design.md) and [report preview](../workbook-pivot-tables/design.md) in core. Verify pictures, text boxes, clipping, alternative descriptions and inert placeholders without optional modules.
- Use one pagination model for preview and [output](../workbook-host-integration/design.md). Include paper, margins, orientation, scale, manual breaks, print areas, repeating titles, headings, gridlines and headers or footers. Cap page discovery and materialize visible pages only. Keep print settings independent from the current scroll position.

## Entry and batch operations

1. Keep input composition, multiline entry, reference picking and formula drafts outside workbook history. Support function hints from static metadata, matching brackets, colored ranges, name scope and formula display. Never calculate in the browser. Closing a draft restores the original selection and leaves the stored result intact.
2. Support fill by copy, directional series, dates and explicit custom lists. Translate references with the existing tokenizer. Handle mixed absolute references, cross-sheet names, shared formulas, out-of-bounds references and unsupported syntax. Clear unproven results and mark downstream displays stale. Use the connected writer when present.
3. Preserve existing default cut, copy, paste, copy expiry and plain-text rules. Add explicit values, formulas, formats, visible-only, skip-blank and transpose modes. Reject an HTML-only paste. Read external tables through an explicit bounded import. A value-only paste from a formula requires a proven result. Keep static text literal. Arithmetic paste needs finite, verified operands. Route formula-dependent or expensive requests to the server.
4. Resolve selection areas, source order, duplicate destinations and visibility before mutation. Preview included, hidden, protected, blank and excluded counts. Bind confirmation to that plan and revision. Reject shape mismatches, ambiguous visibility, expired copies, partial merges and unknown output owners. Recheck permissions, protection, required validation, history capacity and bindings before commit. Use one `WorkbookDocumentStore.transact` call and one undo step. Restore selection on undo.
5. Search one range, sheet or workbook by value, formula text or format. Include direction, case, whole-cell and wildcard modes. Bound matching work, result pages and text growth. Keep stable ordering and record the search revision. Never use stale values as current matches. Check visibility and permissions before returning any result. Freeze all eligible matches before replacement. Recheck each target and refuse a changed plan.
6. Manage defined names and hyperlinks through typed operations. Check name collisions, sheet scope and affected references. Pass external targets through `sanitizeHref` at input. Navigate only on explicit action. Never run a hyperlink formula. Keep stored but unsupported targets inert.
7. Keep ordinary edits subject to existing protection rules. Use separate typed commands for authorized protection changes. Cover workbook structure, sheet restrictions, protected ranges and hidden formulas. Require proof for each protected operation. Refuse unknown algorithms, missing authorization or excessive work. Keep secrets out of the workbook journal and diagnostics. Treat document protection and host permissions separately.

## One-time delimited input and output

Ask for separator, encoding, header, quoting and type choices when ambiguous. Limit bytes, field lengths, rows, columns, selected targets and quoted multiline fields before allocation. Preview invalid rows and retain original text. Keep identifiers such as `000123` distinct from `123`. Refuse malformed quoting or a partial row at the limit. Never turn untrusted imported text into a formula.

Escape leading `=`, `+`, `-`, `@`, tab and carriage return in CSV and TSV output. Test embedded separators, quotes, line breaks and empty trailing fields. Reopen with an independent reader. Check each decoded field for a safe literal prefix. Quoting alone is insufficient. Explain discarded workbook features before export and keep the original workbook intact. Reuse this boundary for [repeatable imports](../workbook-data-preparation/design.md) and evidence exports.

## Format map

Use ECMA-376 Part 1 and the applicable schema. These clauses describe stored data. Use committed cases for interactions, budgets and recovery behavior.

| Subject | Subclauses | Elements and types |
| --- | --- | --- |
| Names and sheets | 18.2.5, 18.2.19, 18.2.28 | `x:definedName` (`CT_DefinedName`), `x:sheet` (`CT_Sheet`), `x:workbookPr` (`CT_WorkbookPr`) |
| Protection | 18.2.29, 18.3.1.85, 18.3.1.71 | `x:workbookProtection` (`CT_WorkbookProtection`), `x:sheetProtection` (`CT_SheetProtection`), `x:protectedRange` (`CT_ProtectedRange`) |
| Cell storage | 18.3.1.4, 18.3.1.40, 18.3.1.96 | `x:c` (`CT_Cell`), `x:f` (`CT_CellFormula`), `x:v` (`ST_Xstring`) |
| Geometry | 18.3.1.13, 18.3.1.73, 18.3.1.54 | `x:col` (`CT_Col`), `x:row` (`CT_Row`), `x:mergeCell` (`CT_MergeCell`) |
| Views | 18.3.1.87, 18.3.1.66, 18.3.1.78 | `x:sheetView` (`CT_SheetView`), `x:pane` (`CT_Pane`), `x:selection` (`CT_Selection`) |
| Styles and links | 18.8.45, 18.8.30, 18.3.1.47 | `x:xf` (`CT_Xf`), `x:numFmt` (`CT_NumFmt`), `x:hyperlink` (`CT_Hyperlink`) |
| Print layout | 18.3.1.63, 18.3.1.62, 18.3.1.3 | `x:pageSetup` (`CT_PageSetup`), `x:pageMargins` (`CT_PageMargins`), `x:brk` (`CT_Break`) |
| Page details | 18.3.1.70, 18.3.1.46 | `x:printOptions` (`CT_PrintOptions`), `x:headerFooter` (`CT_HeaderFooter`) |

## Local acceptance

- Use the [standalone case](../workbook-pro-modules/acceptance.md) and the [1,000-row register](../workbook-pro-modules/professional-workflows.md).
- Fill `=$A2*B$1` from C2 to D4. Require `=$A4*C$1`, no copied cached result and one undo.
- Replace `5` with `55` at three literal matches. Require exactly three replacements and no second pass over new text.
- Repeat with a protected match, an interrupted save, a changed filter and a deleted destination. Require zero partial changes.
- Repeat each command in both adapters, view mode and a restricted connected session. Include composition, bidirectional text, mixed scripts, high contrast, reduced motion and keyboard-only use.
- Run the [action checks](../workbook-action-performance/design.md). Scale unused rows independently. Require zero whole-grid allocations, zero automatic requests and no evaluator in the standalone bundle.

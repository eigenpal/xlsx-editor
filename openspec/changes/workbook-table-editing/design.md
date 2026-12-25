## Format and ownership

Use ECMA-376 Part 1 and the Transitional schema.

| Subject | Subclauses | Elements and types |
| --- | --- | --- |
| Table | 18.5.1.2, 18.5.1.3 | `x:table` (`CT_Table`), `x:tableColumn` (`CT_TableColumn`) |
| Formulas | 18.5.1.1, 18.5.1.6 | `x:calculatedColumnFormula`, `x:totalsRowFormula` (`CT_TableFormula`) |
| Filters | 18.3.1.2, 18.3.2.7 | `x:autoFilter` (`CT_AutoFilter`), `x:filterColumn` (`CT_FilterColumn`) |
| Sort | 18.3.1.92, 18.3.1.91 | `x:sortState` (`CT_SortState`), `x:sortCondition` (`CT_SortCondition`) |
| Validation | 18.3.1.32 | `x:dataValidation` (`CT_DataValidation`) |
| Conditional formatting | 18.3.1.18, 18.3.1.10 | `x:conditionalFormatting` (`CT_ConditionalFormatting`), `x:cfRule` (`CT_CfRule`) |

## Operations

- Preview headers, filters, stripe styles, totals and stored formulas. Preserve unknown table parts and extension rules.
- Create from a range, require unambiguous headers and a unique name, resize, append, rename, delete and convert to a range. Keep stable column IDs and rewrite structured references only with proof. Preserve calculated-column exceptions. Distinguish clearing data, removing a table and deleting worksheet rows. Require explicit destructive intent.
- Sort complete records with multiple keys, direction, case policy, custom order, values, colors and icons. Freeze the comparison inputs before movement. Keep headers and totals fixed. Validate the full affected range. Move associated records and dependent references together. Refuse partial merges, arrays, spills and unverified metadata movement.
- Filter by values, blanks, text, numbers, dates, dynamic periods, color, icon, rank and custom conjunctions. Keep independent hidden-row reasons. Clearing a filter must preserve manual hiding and other filters. Reapply on request. Invalidate visibility-sensitive aggregates and chart bindings. Preserve a manual sort until requested.
- Support list, whole number, decimal, date, time, length and custom validation. Include blank policy, dropdowns, input prompts and alerts. Check paste, fill, automation and single edits consistently. Validate the proposed batch against one staged state. Refuse a mandatory rule if its required calculation is unavailable. Never run validation formulas in the browser.
- Extend conditional rules to expressions, duplicate values, text, dates, ranks, averages, color scales, bars and icons. Preserve priority, stop conditions, mixed references, differential styles and multiple target areas. Use the server for expensive range statistics. Keep visible paint local. Identify unavailable formatting without guessing.
- Plan typed operations in core. Use the same comparison and refusal rules for connected edits. Bound sort buffers, row moves, string comparisons and distinct filter items. Page long filter menus. Confirm the source revision at commit. A cancelled operation must leave row order and visibility untouched.

## Local checks

Use a table with a header, two equal keys, hidden rows, a calculated column and a total. Sort twice, filter, clear, append, rename a column, undo, redo, save and reopen. Verify record identity, visibility, structured references, totals, comments, hyperlinks and protected cells. Test a whole-column filter with three populated rows. Require sparse reads and a bounded list. Compare standalone and connected outcomes on proven local operations. Check unsupported operations leave the package unchanged. Require schema checks, edited repair records, visual fixtures, both adapters and count-based work checks.

## Core ownership of structural edits

Core owns movement of ordinary worksheet metadata even without optional modules. Before changing rows or columns, classify each affected object by identity, target range and reference semantics. Cover insert, delete, cut, copy, paste, clear, sort, table resize and undo independently. Move notes and associated anchors with their records when the operation moves records. Keep range rules attached to their intended scope. Transform relative formulas from their original base. Split or shrink target ranges only with verified semantics. Check empty targets and the last row and column. Check table, filter, conditional formatting, validation, hyperlink, note and protection metadata before committing together. Never widen edit permissions by moving a protected boundary. Refuse ambiguous movement without a partial write. Keep the existing refusal for any extension, diagram, pivot or selector without a verified owner.

Use ECMA-376 Part 1, 18.7.3 for `x:comment` (`CT_Comment`), 18.3.1.47 for `x:hyperlink` (`CT_Hyperlink`), 18.3.1.71 and 18.3.1.72 for `x:protectedRange` (`CT_ProtectedRange`) and `x:protectedRanges` (`CT_ProtectedRanges`). Apply `x:sheetProtection` (`CT_SheetProtection`, 18.3.1.85) and `x:workbookProtection` (`CT_WorkbookProtection`, 18.2.29). Preserve protected settings. Require an authorized unlock before changing them.

## Local and connected rules

- Standalone sorting and filtering use literals or proven current keys. Refuse stale formula keys and explain the required calculation. A connected host pins edit revision and result generation. Every connected commit goes through the authorized writer. Move planning to the server when a local cost estimate exceeds configured work or memory.
- Keep filter reasons separate during the session. `x:row/@hidden` (`CT_Row`, 18.3.1.73) records a single flag. On reopen check supported criteria against trusted current values. Matching criteria alone cannot disprove manual hiding. Keep ambiguous rows hidden and expose uncertainty. Never invent file metadata to encode session reasons.
- For literal data, compute bounded range statistics once per relevant revision outside paint over existing cells. Charge actual visits and distinct items. Invalidate affected summaries after edits. Use the server for expensive summaries and formulas. Mark stale or unavailable rules explicitly.
- Check literal lists and constant numeric, date, time and text-length operands locally. Apply `allowBlank` to genuinely empty inputs. Test empty text separately. For enabled alerts use `ST_DataValidationErrorStyle` (18.18.18). The planned interaction refuses `stop`, requires explicit approval for `warning` and informs for `information`. Preserve disabled alerts. Do not treat disabled alerts as mandatory restrictions. Require independent fixture evidence for these interaction rules. When a formula operand cannot run, block mandatory validation and report unavailable advisory checks. Never claim that an unchecked input passed. Noninteractive callers must supply an explicit policy for warnings.
- The first step (task 2.5) checks literal lists and literal `whole` and `decimal` comparisons with an enabled `stop` alert, for typed and pasted values. The check is in the editor, before the store or a connected session gets the ops. So undo, receipts and automation writes keep their behavior. A rule outside this subset is not checked yet. The support row says so. The refusal by a `stop` alert and the use of each matching rule are choices of this change, because ECMA-376 names only the alert icon. Where the standard is silent on a value (letter case, spaces, the ends of a range, a number stored as text), the check accepts it. Task 2.6 collects independent evidence before a rule becomes stricter.
- Include one-time split into columns and duplicate removal in core. Preview destructive changes and preserve leading zeros. Reusable sequences, joins, schema checks and refresh belong to the data preparation module.

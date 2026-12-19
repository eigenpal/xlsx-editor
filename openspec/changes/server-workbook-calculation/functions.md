# Worksheet function inventory

Use the [alphabetical register](function-register.md) to find each identifier, family, definition and planned treatment. The register covers 356 standard names and 170 additional function names. It also tracks nine field operations. These 535 entries include aliases and restricted functions. They do not represent 535 implemented calculations. The editor currently evaluates no worksheet formulas. See `values.formula-evaluation` in the [support matrix](../../../docs/site/data/support-matrix.ts).

## Additional cases to investigate

Keep these 17 identifiers separate from the 535 entries until their contexts have independent evidence.

- Regional conversions and compatibility names: `DATESTRING`, `NUMBERSTRING`, `ISTHAIDIGIT`, `ROUNDBAHTDOWN`, `ROUNDBAHTUP`, `THAIDAYOFWEEK`, `THAIDIGIT`, `THAIMONTHOFYEAR`, `THAINUMSOUND`, `THAINUMSTRING`, `THAISTRINGLENGTH`, `THAIYEAR`.
- Check the context of `LONGTEXT`, `PQSOURCE` and `QUERYSTRING`. Never execute a data query from a formula.
- Treat `PY` as inert embedded code. Preserve the expression and any associated parts.
- Route `SERIES` to chart binding tests in the diagrams module. Never count chart syntax as a worksheet calculation.

Keep saved helpers such as `_xlfn.SINGLE` and `_xlfn.ANCHORARRAY` separate from user-callable functions. Test explicit intersection and spill references independently. Preserve unknown prefixes, retired names, extension calls and macro sheet commands. Do not enumerate arbitrary user-defined names as built-ins. Test local named functions separately from native extensions. Reconcile new identifiers against the register before each release. Report the exact tested set and unresolved signatures.

## Delivery groups

| Group | Work and evidence |
| --- | --- |
| Scalar foundation | Start with the first set in `workbook-formulas`. Check operators, omitted arguments, lazy branches, blank cells, errors and reference coercion. |
| Criteria and reduction | Add conditional counts, sums, averages, database criteria, subtotals and filtered rows. Test wildcards, duplicates and nested totals. |
| Lookup and references | Cover exact, approximate, reverse and binary searches, unsorted inputs, relative names, multiple areas and references returned by functions. |
| Numbers, units and text | Cover trigonometry, rounding, bit operations, complex values, conversion, Unicode, byte counts, patterns and formatting. Bound intermediate strings. |
| Date and time | Cover both date systems, serial boundaries, fractions, week rules, business calendars, injected time and explicit regional settings. |
| Statistics and finance | Cover distributions, tails, inverses, regression, forecasting, depreciation, day counts, securities and iterative rates. Test domains and convergence. |
| Arrays and bindings | Cover matrix operations, grouping, stacking, sorting, spill references, implicit intersection, lexical scope, recursion and higher-order functions. |
| Workbook information | Cover formula text, reference identity, metadata, scoped names, local pivot results, field access and safe error inspection. Never reveal host details. |
| Restricted operations | Preserve identifiers and arguments. Distinguish missing data, unsupported syntax and prohibited execution. Verify zero side effects. |

## Assign work by signature

Use [server tasks](tasks.md) for calculation and [the first set](../workbook-formulas/tasks.md) for the initial 26 functions. Split a family into independent tested signatures. Keep an unverified mode visible, even when other modes pass.

| Primary task | Cases |
| --- | --- |
| 4.1, 4.8 and 4.9 | Inventory, syntax, serialization, aliases, evidence and per-mode status for every row |
| 4.2 | Criteria, database, lookup, reference, information, logical and reduction calls |
| 4.3 | Conversion, engineering, arithmetic, trigonometry, calendar, time, text and bounded data decoding |
| 4.4 | Statistical, matrix, forecast and financial methods with independent expected values |
| 4.5 | Array outputs, bindings, nested functions, dynamic targets and spill behavior across families |
| 4.6 | Compatibility forms, snapshot, context, multidimensional and field operations, prohibited calls and report reads |
| 4.7 | Reconcile the register and each separate investigation. Retain a reason and a test for every exception. |

Start restricted-operation tests when registering a name. Never wait for 4.6 to prevent execution. Check each required combination. For example, a lookup returning an array needs both lookup and spill cases. For each partial entry record the verified modes, unresolved modes, next failing case and owning task. Resume from that case. The parent task stays open until all required modes have evidence.

## Coverage contract

Maintain one versioned server registry with canonical name, serialized spelling, aliases, signature, argument kinds, evaluation order, result shape, dependency rules, volatility, cost model, evidence and status. Preserve prefixes such as `_xlfn.`, `_xlws.` and `_xlpm.` in saved text. Resolve prefixes only in their documented context.

Track serialization helpers separately from callable names. Discover new identifiers from approved synthetic cases. Require explicit review of additions, removals and changed signatures.

For every entry, require ordinary, boundary, error, coercion, array or reference and save cases where applicable. Record why any case does not apply. Test every optional argument and supported mode.

Compare numbers with an explicit per-case rule. Use exact types, text, error codes, shapes and addresses. Require independently justified tolerances for numerical methods.

Check residuals and failure to converge. Bind evidence to the input digest. A missing, stale or skipped case prevents a support claim.

Use separate states for planned, partial, verified, input required and prohibited. Report coverage by family and signature. Count partial, unavailable and prohibited entries outside verified coverage. For full coverage require all applicable signatures and modes. Publish remaining exceptions explicitly.

- Keep `HYPERLINK` inert. Never invoke `CALL`, `REGISTER.ID`, `RTD`, macros, embedded code or arbitrary user functions.
- Never fetch for `WEBSERVICE`, `IMAGE`, translation, market data, cube functions or external references. Plan pure reads only from explicitly supplied, authorized and versioned data where semantics permit. Invalidate readers when that version changes. Preserve unknown formulas and report the reason when data is absent.
- Treat `FILTERXML` as bounded untrusted XML. Refuse external entities and unsupported query syntax. Keep expression functions such as `LAMBDA` inside the bounded interpreter. Never compile workbook text as host code.

## Formula entry and stored names

The [input reader](../../../packages/core/src/store/formula/format.ts) currently checks new calls against the standard name list. An evaluator alone cannot make a new function available for entry. Keep the default input rules until a specific extension has syntax and round-trip evidence.

1. Track independent states for read and preservation, new input, reference translation, calculation and verified save. For each signature record its typed spelling, stored spelling, prefix, argument rules and applicable contexts. Do not expand the generated list of 356 standard names with extension names.
2. Keep verified static syntax in core. Keep implementations, dependency rules and evaluation budgets in the server. Never import executable handlers through the syntax catalog. A workbook or remote endpoint cannot grant itself new syntax.
3. Apply the same bounded grammar and scope checks to entry, paste, fill, automation and the connected writer. Preserve the original spelling of untouched formulas. On new input, encode saved prefixes exactly once. Check sheet-local name conflicts, stored helpers, lexical parameters, dynamic references and spill syntax separately.
4. For a verified binding expression such as `=LET(x,1,x)`, test entry, translation, undo, redo, save and reopen. Expect 1 only after an authorized server calculation. Without a verified syntax record, require `unsupported-function` on entry. Preserve a preexisting expression in either case. Refuse a move that cannot preserve its binding.
5. The approved input set never overrides prohibited execution. Verify zero external actions for every restricted entry.

## Local inventory check

Run from the repository root with the local standard present. This checks the register against the standard and the planning totals. It does not evaluate formulas.

```sh
bun -e '
import { PREDEFINED_FUNCTIONS } from "./packages/core/src/store/formula/predefined-functions.generated.ts";
const file = await Bun.file("openspec/changes/server-workbook-calculation/function-register.md").text();
const index = await Bun.file("reference/ecma-376/part1/text/index.tsv").text();
const clauses = new Map(index.split("\n").map(line => line.split("\t").slice(0, 2)));
const entries = new Map();
for (const line of file.split("\n").filter(line => line.startsWith("| `"))) {
  const fields = line.split("|").slice(1, -1).map(s => s.trim());
  const name = fields[0].slice(1, -1);
  if (fields.length !== 7 || fields.some(s => !s) || entries.has(name)) throw Error(name);
  if (fields[2] !== "Extension" && clauses.get(fields[2]) !== name) throw Error(name);
  entries.set(name, fields);
}
for (const name of PREDEFINED_FUNCTIONS) {
  if (!entries.get(name)?.[2].startsWith("18.17.7.")) throw Error(name);
}
const roles = { "First set": 26, Local: 474, Snapshot: 12, Context: 8, Field: 9, Inert: 5, Report: 1 };
for (const [role, count] of Object.entries(roles)) {
  if ([...entries.values()].filter(row => row[3] === role).length !== count) throw Error(role);
}
const first = "ABS AND AVERAGE CONCATENATE COUNT COUNTA IF IFERROR INDEX LEFT LEN LOWER MATCH MAX MID MIN NOT NOW OR RIGHT ROUND SUM TODAY TRIM UPPER VLOOKUP";
for (const name of first.split(" ")) if (entries.get(name)?.[3] !== "First set") throw Error(name);
for (const name of ["CALL", "HYPERLINK", "REGISTER.ID", "RTD", "WEBSERVICE"]) {
  const row = entries.get(name);
  if (row?.[3] !== "Inert" || row[4] !== "Never" || row[6] !== "Refuse") throw Error(name);
}
const distinct = new Set([...entries.keys()].map(name => name.toUpperCase()));
if (distinct.size !== entries.size || entries.size !== 535 || PREDEFINED_FUNCTIONS.size !== 356 ||
    [...entries.values()].filter(row => row[2] === "Extension").length !== 179) throw Error("Review the inventory");
console.log("Verified", entries.size, "identifiers and their planned treatments");
'
```

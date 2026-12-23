# Local acceptance plan

## Checks available during planning

Run from the repository root with the local standard present.

```sh
openspec validate typed-ooxml-workbook-editor --strict
openspec validate workbook-formulas --strict
openspec validate server-workbook-calculation --strict
bun run reference:check-citations
bun run check:terminology
```

Archive order matters. The cell value requirements first enter the main specifications with `typed-ooxml-workbook-editor`. Check the order in a disposable copy. Keep the active changes open until implementation finishes.

```sh
sh <<'SERVER_CHECK'
(
  set -e
  work=$(mktemp -d)
  trap 'rm -rf "$work"' EXIT
  cp -R openspec "$work/"
  cd "$work"
  for change in typed-ooxml-workbook-editor workbook-structure-editing workbook-formulas server-workbook-calculation
  do
    openspec archive "$change" --yes
  done
  for capability in workbook-cell-values workbook-formula-engine server-workbook-calculation
  do
    openspec validate "$capability" --type spec --strict
  done
)
SERVER_CHECK
```

## Manual calculation and recovery

Run `bun run test:server-quantity --mode pure` to check the manual quantity case and its diagnostic controls. Use the [isolated procedure](../../../packages/server/README.md#manual-calculation-checks) for the live writer and recovery cases. Require both cases from one run. Reject incomplete evidence, missing links and unexpected work. The pure tests alone cannot establish recovery after worker loss.

## Checks to add before release

Add the following commands with the corresponding tasks. Run heavy checks one at a time. Use generated synthetic inputs, fixed seeds, a supplied clock and recorded expected results.

Require a hard resource boundary for stress checks. Never exhaust the host to test failure. Run the ESM worker with the CI runtime (`node-version: 24`) in a local isolated container or virtual machine.

Use a delegated cgroup v2 subtree with a separate supervisor and a child group per workbook. Check `memory.max=1073741824`, `memory.swap.max=0`, `cpu.max=100000 100000` and `pids.max=64` before launch. Deny network access to workers.

Give the harness a separate control channel. Check `memory.peak`, `memory.events` and `cpu.stat` from outside the child group. Require an increase in `oom_kill` for the hard memory case.

A heap exception alone fails that case. Use a trusted fault injector in the disposable worker only. Never disable production checks for workbook inputs.

Run pure tests on hosts without hard isolation. Report missing isolation, missing evidence and skipped cases as gaps.

| Proposed command | Required result |
| --- | --- |
| `bun run check:server-boundaries` | Verify package scope, headers, peer identity, server-only exports and absence from browser import graphs and built artifacts. |
| `bun run test:server-calculation` | Run function cases, graph comparisons, typed edits, automation batches, mode changes, save and recovery. |
| `bun run check:server-functions` | Reconcile every catalog entry with its implementation status, cases, evidence and public claims. Reject unknown omissions. |
| `bun run test:server-session` | Connect both adapters to a local process. Replay latency, duplicate requests, reordered results, disconnection and cancellation. |
| `bun run bench:server-calculation` | Record cold open, graph build, warm edit, full calculation, rebuild and save separately. Check the budgets below. |
| `bun run test:server-limits` | Inject failures at each boundary. Verify durable recovery, resource release and service for a second workbook. |

## Correctness

1. Set `Inputs!A1=2`, `Inputs!A2=3`, `Totals!B1=SUM(Inputs!A1:A3)`, `Totals!C1=B1*2` and `Totals!D1=7*7`. Calculate once. Expect 5, 10 and 49. Write 4 into the empty `Inputs!A3`. Expect 9 and 18. Verify two evaluations and no evaluation of D1. With diagrams task 4.1 installed, require one coherent chart update.
2. Replace B1 with `=Inputs!A2`. Change A1. Expect no evaluation of B1 or C1. Undo both edits and redo them. Verify graph membership, cache types and history length after every operation.
3. For each of 200 fixed seeds, apply 100 edits across worksheets. Include clear, paste, formula replacement, names, structural edits, visibility, dynamic targets, spills, cycles and manual batches. Compare every result after each calculation with a fresh rebuild using identical inputs. Compare type, value, array shape, error, stale state and reason. Include unaffected cells and blocked readers. Use independent expected cases too. A common evaluator can reproduce the same error twice.
4. Save, reopen and inspect formulas, caches, flags, chain removal, unknown parts and relationships. Run `bun run fixtures:check`, `bun run validate:xsd` and the save check with a repair record for each copy. Run fidelity checks for changed visuals, adapter parity and browser tests. Require zero repairs.
5. Interrupt an accepted edit before its receipt reaches the client. Replay it once. Deliver an old result after undo, then drop a page. Expect one edit, no stale overwrite and a consistent resync.

6. Calculate B5 after editing A5. Submit another edit using the same edit revision across result publication. Undo both edits, then redo one. Check restored row contents, B5 freshness, selection and both history stacks. Repeat after a structural undo, process loss and checkpoint replay. Reject internal and inverse operations from clients.
7. Expire the writer lease while a save runs. Acquire a new lease and submit another edit. Reject all old writes. Expire a pending calculation and check that its invalidations survive.
8. Before task 6.4, save a pending edit with the default policy. Require a calculation-required response, zero implicit evaluations and an unchanged file. Test explicit calculation followed by save, explicit stale save and `calcOnSave="0"` independently. After qualification, repeat the default save with pending work in manual mode. Expect one bounded run. Saving a current revision starts none. Save an unsupported formula with default settings. Expect an incomplete file and an explicit diagnostic. Repeat with a worker timeout. Expect refusal until the user explicitly chooses a stale save.

9. Fill four idle storage reservations and admit two active workbooks. Reserve a full temporary save. Verify the total stays at 4 GiB. Refuse a seventh session. Queue a second save until the first releases its slot. Inject a compaction failure. Verify that the server retains the original slot without losing edits. Separately, leave two workers idle and activate a third session before the idle timeout. Verify checkpoint, exit, release and replacement in that order. Peak resident workers must stay at two. Restore the evicted workbook and verify its receipt and undo state. Make both workers ineligible and require a capacity refusal without a third launch.

10. Test `x:workbookPr/@date1904` (`CT_WorkbookPr`, 18.2.28) in both date systems. Check boundary serials and round trips.
11. Test `fullPrecision="0"` with mixed formats. Refuse unsupported precision changes. Require explicit acceptance before irreversible rounding.

    The verified subset covers number formats with a fixed count of decimal places (`x:numFmt`, `CT_NumFmt`, 18.8.30 and 18.8.31). A formula reads the displayed value of each input. Its own displayed value becomes its result. The first expected amount is the example of 18.2.2: two cells of 10.005 give 20.02. Stored inputs never change.

    The format is the one that `x:xf/@numFmtId` names (`CT_Xf`, 18.8.45), also with `applyNumberFormat="0"`. The evidence is cell B26 of `fixtures/cell-styles.pdf`.

    A run publishes nothing when a formula needs any other displayed value. `General`, percentages, scaled numbers, scientific notation, fractions, dates, conditional formats and hidden numbers have no committed evidence yet. A zero that shows as a dash or a word, as in accounting formats, has no measured calculation. The same holds for a number of either sign that is zero or rounds to zero in a section with no `0` placeholder. There `#` shows nothing and `?` shows a space (18.8.31), so 0 in `#,###` is empty and -0.4 in `#;-#;"-"` is only a dash. A literal separator next to the digits can look like a decimal point. A calculated half such as `1.3*1.15` also stops the run, because 15 and 17 significant digits round it differently. Add measured cases before extending the subset.

    The refusal has one code for all of these causes. It names no cell and no format. A refused run is not a cancellation. Without a current generation, each cell keeps its state from before the run. Over a current generation, the run is recorded as rejected and a cell with no result is `failed`, so a save after calculation does not take a partial generation as complete. Test this through the writer calculation and the save, not only through the ledger.

    A number that does not fit its column shows number signs and no digits, as `fixtures/text-layout.pdf` shows for a fixed format. No committed case measures a calculation that reads such a cell. A cell therefore needs proven space, counted in the maximum digit widths of `x:col/@width` (`CT_Col`, 18.3.1.13). The count takes five digits for the padding, because 5 pixels are at most five digits. It takes one digit for each digit and common mark, and two for each other character. These limits hold for the open faces of the fixtures and for the names with the same advance widths. The font of the cell must be the default font, in the same size or smaller. This count refuses some cells that do show their digits. A measured case can narrow it.

    A hidden sheet, row or column, a covered cell of a merged range, rotated or repeated text, and a rule that hides the number also stop the run. A sheet with more than 256 merged ranges has no verified numbers.

    The facts of the styles and the sheets are read in charged steps that yield and stop. The writer keeps them for each unchanged list. An edit of a value reads no style list again. A list of more than 16,384 number formats or 65,536 other style records stops the run with `work-limit`.

    Many cell formats can name one font, fill or border, and core reads its content for each of them. A charged step therefore also visits each element that core reads below an entry. An entry stops the run with `work-limit` when its attributes and child nodes, plus one for each 256 characters of an attribute value, exceed 128. This covers `x:font` (18.8.22), `x:fill` (18.8.20), `x:border` (18.8.4), `x:xf` (18.8.45), `x:numFmt` (18.8.30), `x:cellStyle` (18.8.7) and `x:rgbColor` (18.8.34). The color scheme (20.1.6.2) and the font scheme (20.1.4.1.18) of the theme have a limit of 1,024. Content that core does not read, such as `x:extLst` of an `x:xf`, does not count. The attributes of a row are read once for all of its cells. A stopped read keeps no fact of an unfinished list. Test each kind of entry with many formats that share it, and check the visits of the stopped run.

12. Calculate `NOW()` on two worksheets with one supplied time. Both must produce the same serial.
13. Change a cell read by a custom validation rule and a conditional format. Verify rejection or one coherent accepted update.
14. Undo a spill owner and verify removal of only owned cells. Test blocked growth against a report in both directions.
15. Test a manual report source edit through a direct reference and a report lookup. Keep both stale until refresh.

## Qualification by capability

Run the base calculation checks without optional handlers. Require explicit refusal or stale results for unavailable capabilities. The base includes the numerical, array, lookup and scale workloads below. Repeat affected correctness, load, soak and failure cases with each optional handler and with the supported combinations. Keep automatic work disabled for an unverified handler. Record these cases as pending until that handler passes. A missing handler cannot count as a successful refresh or analysis test.

## Diagnostic evidence

Use the [server diagnostic cases](diagnostics.md) at each new boundary. Start with the worker before adding transport. For every size case, record the useful answer, work counts, peak and released resources, and cause of any fallback. Use separate runs for detailed recording and ordinary timing. Verify matching outcomes and workload parameters. Test the recorder under pressure. Independent supervisor evidence must survive lost worker records. A containment result cannot substitute for an incomplete calculation trace or a missing user-visible result.

## Size and failure matrix

Generate sizes from trusted test constants. Never expand a worksheet rectangle into empty cells. Run the mandatory in-memory cases under the design profile. Require correct results within budget. A refusal on a required success case fails. For larger cases require safe refusal until the paged store passes.

| Case | Workload | Assertion |
| --- | --- | --- |
| Sparse | 100,000 independent input and formula pairs across ten sheets. Edit one input 1,000 times sequentially. | One formula per edit, zero graph rebuilds, zero full sheet scans. |
| Depth and width | A 50,000-cell chain, 50,000 readers of one cell and a diamond with a shared output. | No recursive overflow. Each dirty formula runs once per stable pass. |
| Ranges | 10,000 overlapping full-column sums with 1,000 populated inputs. Insert a value into a gap. | No edge per empty cell. Compare totals and visited ranges. |
| Numerical work | A 256 by 256 matrix product, 100,000 sorted lookups and 10,000 financial root searches. | Check known answers, residuals, iteration caps and index reuse. |
| Arrays | Sort and group 100,000 rows, then block and shrink the spill. Request a full-grid array separately. | Correct ownership and shape. Refuse the oversized result before allocation. |
| Scale | One million input and formula pairs in one worksheet within read limits. Then request ten such worksheets. | Require the single sheet after paging. Reject the larger input at the first byte or element limit, even with paging. |
| Burst | Submit 1,000 changes during a slow run. Drain a second workbook and stall the first reader. | Apply backpressure. Drain all edits without a cold restart. Bound queue and output. Preserve every accepted edit. Publish only the latest valid revision. |
| Exhaustion | Lower each budget independently. Test malformed compressed parts, deep formulas, text growth, pattern limits, dynamic cycles and data table products. | Typed refusal, no partial cache, no external traffic and no infinite retry. |
| Process loss | Use a disposable worker with a reduced hard memory limit. Trigger a real limit exit, a CPU stall and termination during save separately. | Supervisor survives. Recover accepted edits. Verify unchanged published file and successful next job. |
| Retention | Repeat open, edit, cancel, save and close 100 times. Fill the journal and temporary disk separately. | No leaked workers, handles, reservations or temporary objects. Preserve the last recoverable revision. |

For the paged case, alternate 100 edits between the first and last row. Require one dependent evaluation per edit and p95 below 500 ms after warm-up. Measure copied rows and validation visits.

Fail any warm update that scans all rows. Compare estimated allocation charges with actual peaks during open, edit, save and recovery. Run against the existing store first to identify linear work.

Require indexed row updates and incremental validation before claiming scale.

Record peak process-group memory, CPU time, elapsed time, queue delay, results, allocations, graph visits, cache hits, transmitted bytes and cancellation latency. Check peak memory independently of sampled heap usage. For the sparse case, exclude 20 warm-up edits.

Target p95 below 100 ms and p99 below 250 ms for the remaining edits. Require median warm CPU below 10% of a full calculation over the same inputs. Run five full calculations for the baseline.

Verify the second workbook completes a small warm edit within one second during failure. Require supervisor memory after cleanup within 32 MiB of the warmed baseline. Store the profile, seeds and machine-readable counters.

Fail on missing samples or exceeded limits. These are acceptance targets, not measured performance.

## Work and timing decisions

Require [action performance tasks 2.1 to 2.3](../workbook-action-performance/tasks.md) before accepting the sparse and paged targets. Run the same store counters in the server benchmark. Gate CI on exact evaluations, edge visits, scans, copies and builds. Enforce isolation and deterministic limits on every qualified runner. Use elapsed targets for local acceptance on the specified profile. Do not gate ordinary CI on variable wall time. Report insufficient sample counts instead of inventing percentiles.

## Independent numerical checks

Run each workload separately. Compare the entire output, including the final row and column.

- For `MMULT` (ECMA-376 Part 1, 18.17.7.217), use one-based indices from 1 through 256. Set the first matrix entry at row i and column k to i + k. Set the second at row k and column j to k + j. Expect `256*i*j + (i+j)*32896 + 5625216` at each output position. This case requires 16,777,216 scalar products with exact integer results. Repeat with incompatible dimensions and expect `#VALUE!`.
- For `MATCH` (18.17.7.204), store the even integers from 2 through 200,000 in ascending order. For each index i, search for `2*i+1` with match type 1. Expect position i. Change a key, preserve order and verify index invalidation before repeating.
- For `IRR` (18.17.7.173), generate 10,000 cash flows of three periods. For each integer k from 1 through 10,000, use `[-100000000, 0, (10000+k)^2]`. The positive root is `k/10000`. Compare the discounted sum with zero using the approved numerical tolerance. Add a separate case that exhausts the iteration budget. Check that the job reports the limit.

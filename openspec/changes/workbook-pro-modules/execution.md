# Implement the workbook plans

Start here for a new run or a restart. These plans describe work to do. [Support evidence](../../../docs/site/data/support-matrix.ts) describes current behavior.

## Starting instruction

> Follow `openspec/changes/workbook-pro-modules/execution.md` in the checkout containing these plans. Run the read-only task check. Implement the first ready task and verify it before checking its box. Continue through independent ready tasks. Keep blocked work open. Respect the hands-on checkpoint and the package boundaries. Measure work with each feature. Identify the caller, the owner, the first incorrect result or excess work, and its cause. Report verified behavior, evidence gaps, failed checks and the next ready task at each handoff.

## Product boundaries

| Owner | Deliver here | Keep outside |
| --- | --- | --- |
| Core | Open, preview, everyday editing, table controls, sorting, filtering, local save and transparent stale states | Worksheet evaluation, heavy jobs and optional editors |
| `@xlsx-editor.dev/pro` | Independent `./diagrams`, `./pivots`, `./data`, `./analysis`, `./audit`, `./dashboards`, `./review` and `./collaboration` | A second core, implicit registration or a browser evaluator |
| `@xlsx-editor.dev/server` | Authorized connected edits, affected calculations, result publication, large jobs, resource limits and recovery | Browser imports, automatic uploads and external execution |
| Host | Identity, grants, snapshots, receipts for decisions, storage, policy and authorized delivery | Treating a workbook field as a security grant |

Use the EigenPal Pro License for the optional modules, server, automation and paginated output. Keep a single peer core. Retain the existing automation model and the separate output package. Build [accounting and construction workflows](professional-workflows.md) with the same grid, typed edits, decision journal and calculation engine. Check the [inventory](features.md) and [package design](design.md) when scope overlaps.

## Start or resume from the repository root

1. Read [repository instructions](../../../AGENTS.md). Check for the local standard before any investigation. Follow the checkout instructions for obtaining missing prerequisites. Read the [repository map](../../../docs/repo-map.md) and [production authority](../typed-ooxml-workbook-editor/design.md).
2. Inspect the worktree and unfinished changes. Preserve existing edits. Check the [task order](sequence.md) against the actual task files.

   ```sh
   git status --short
   bun openspec/changes/workbook-pro-modules/next.mjs
   openspec validate --all --strict
   ```

3. The helper lists the first unchecked task in each ready row, in priority order. Add `--json` to see prerequisites for waiting rows. The helper never writes files, runs tasks or approves a checkpoint. Each ready or waiting row includes `workCheck.case`, `workCheck.measure` and `workCheck.fault` from the [work checks](work-checks.md). These fields name a case for the current step. Use the row's `proof` and the task text for exact scope. Select a closer case when needed. Add one for every new route or caller. Never inject a fault into a real workbook or a live session. Only `tasks.md` checkboxes record completion. A row is complete when every listed task is checked. Checkboxes show recorded progress. Recheck the relevant evidence after a restart or changed dependency.
4. Read the selected change's proposal, design, requirements, task and linked acceptance cases. Confirm the underlying behavior, current tests, applicable format subclauses and schema types. Check existing evidence before adding a feature. Preserve verified behavior and all unrelated user changes.
5. If the task is partly implemented, reproduce its current result first. Continue from the smallest missing behavior. If a check fails, repair its cause before adding behavior in the same area. Keep the task open if proof is missing. Continue with the next independent ready row.

## Check the test environment

At startup, check the [server isolation prerequisites](../server-workbook-calculation/validation.md). Repeat before worker tests in server task 1.2a. Verify effective process-group limits, storage, denied network access and independent supervisor readings in a disposable environment. A heap limit alone cannot provide this isolation.

If isolation is unavailable, record the missing evidence. Leave worker and dependent checks open. Continue with independent standalone rows and small trusted cases. Never run exhaustion tests on the development host. Run the isolated formula benchmark at its caps only on a host with enforced memory and CPU limits.

## First task and first working result

Start at [action performance 1.1](../workbook-action-performance/tasks.md) for a fresh plan.

```sh
bun test scripts/bench/edit-bench-gates.test.ts
openspec validate workbook-action-performance --strict
```

Read [the action design](../workbook-action-performance/design.md) and the [existing counters](../../../scripts/bench/edit-bench-gates.test.ts). For open, commit, scroll and sheet switch, identify each owner, input, visible result, counter and unmeasured phase. Keep the existing thresholds. A passing test that misses a phase does not establish zero work. Use the [diagnostic guide](../workbook-action-performance/diagnostics.md) to reproduce an existing measurement. Separate available commands from planned commands. Record missing phases before adding the first probes. Implement the missing counters and generated cases before optimizing reads. Task 4.1 precedes section 2. The next planning task identifies fixtures and evidence for the first two cases. It cannot establish implementation support. Check each capability as it lands and repeat its checks in task 2.4.

The first connected result is the [quantity case](acceptance.md) in server task 3.7. Use an isolated writer and explicit manual calculation. Verify 31 becomes 41 and only D2 and D4 recalculate. Check the stored values after reopen, retry, undo, redo and recovery. Use the acceptance table for the exact cases at each stage. This first result needs neither a complete function catalog nor a chart editor. In server task 8.3, follow the [server diagnostic case](../server-workbook-calculation/diagnostics.md). Prove a second reader reuses the result. Inject an extra evaluation and check that the report identifies its caller. Repeat through each adapter when the session transport lands.

## Work on one task

1. **Protect the workbook.** Start with a synthetic case, untouched parts and an independent expected result. Test a successful edit and a refusal. Require atomic updates through `WorkbookDocumentStore.transact`. Preserve history on a derived result. Write derived caches only on a validated save copy.
2. **Verify display before adding controls.** Use the same layout and paint pipeline for preview and evidence. Include a reference PDF for rendering changes. Keep unknown data inert and preserve unrelated parts.
3. **Implement one supported case.** For a broad task, split work by operation, function signature or fixture family. Keep the parent unchecked until every required case passes. Track partial coverage with tests and evidence records. For an optional module, verify its export, license, registration, disposal and standalone fallback before checking the first feature. Verify each module alone. Repeat with its peers at integration. Never represent a stored result, unavailable source or skipped test as current support.
4. **Bound work.** Add a measurement when you add a reader, cache, job, subscription or input route. Check the actual result first. Trace the work from its caller to its owner, including delayed work and cleanup. Compare cold, warm and invalidated reads with an uncached answer. Check the first correct display and the next input. Check the applicable work limits. Show that a deliberate regression fails for the expected reason. Record the reproduction command, the first unexpected difference and any missing evidence. For [server workloads](../server-workbook-calculation/validation.md), require hard isolation before stress tests. Missing isolation blocks that evidence. Never exhaust the development host or enable automatic work without its checks.
5. **Verify the complete path.** Run focused tests, applicable [repository checks](../../../AGENTS.md) and strict validation for changed plans. Check save, reopen, schema, repair records and relevant visual evidence. Test both adapters for controls. Verify the public surface, localized text, package boundaries, notices, changesets and support rows when applicable.
6. **Record completion.** Check only the verified task. Rerun the helper. Continue to the next ready task. Do not mark unrelated tasks complete because a broader test passed.

## Special checks

- Use the [function register](../server-workbook-calculation/function-register.md) and [coverage rules](../server-workbook-calculation/functions.md). The initial 26 functions are a subset. Track 535 entries and 17 separate investigations. Never count inert operations as calculations. Test coercion, errors, dependency updates, work limits, save behavior and independent numeric results per signature.
- Verify standalone, missing-module, denied-access and disconnected behavior before advertising a connected feature. Verify one coherent result across formulas, reports, charts and views. Run the [integrated cases](acceptance.md) again after changes.
- Use [server task 6.4](../server-workbook-calculation/tasks.md) for automatic worksheet calculation, including automatic runs on save. Qualify each optional handler separately under task 7.6. A missing handler stays unavailable.
- Only a recorded hands-on review and resolved blockers satisfy [core editing task 7.8](../typed-ooxml-workbook-editor/tasks.md). Only explicit user feedback can establish this decision. Never infer it from test results or elapsed time. Do not check 7.8 on the user's behalf without that feedback. Confirm the evidence again at readiness. Neither the helper nor a checked box replaces that evidence. Work on the other rows can continue. Use two real sessions for collaboration checks once authorized.
- Initial publication in [base editor task 8.3](../typed-ooxml-workbook-editor/tasks.md) is outside this plan. A completed task list does not authorize publication or release. Rehearse [archive order](acceptance.md) only on a disposable copy. Keep unfinished changes active. Archive this coordinating change last. Before moving a dependency, repair active links to its new location.

## Handoff after an interruption

Record the change and task ID, verified cases, failing or skipped checks, remaining work and next independent task. Include the [work summary](work-checks.md) so the next run can reproduce the measurement. Use test names, fixture IDs and reproducible commands. Keep private data and investigation notes outside public artifacts. Retry a failed operation only after checking its durable receipt and current revision. If all remaining work needs missing evidence, identify the exact dependency and retain the unchecked tasks.

When the plan changes, update the [task order](sequence.md) and its [work checks](work-checks.md) together. Keep prerequisites above their readers. Run the task check, strict validation and the disposable archive rehearsal again. Run `bun test ./openspec/changes/workbook-pro-modules/next.test.mjs` to simulate restarts without changing any task. The helper rejects duplicate, unassigned, unknown or out-of-order task records in mapped changes. It also rejects missing, duplicate or unowned work checks. A valid plan does not prove a feature works. An archived prerequisite needs its completed task record. An absent record cannot prove completion.

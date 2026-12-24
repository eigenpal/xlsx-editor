<p align="center">
  <a href="https://www.xlsx-editor.dev/">
    <picture>
      <source media="(prefers-color-scheme: dark)" srcset="https://raw.githubusercontent.com/eigenpal/xlsx-editor/main/.github/assets/readme-logo-dark.svg" />
      <source media="(prefers-color-scheme: light)" srcset="https://raw.githubusercontent.com/eigenpal/xlsx-editor/main/.github/assets/readme-logo-light.svg" />
      <img src="https://raw.githubusercontent.com/eigenpal/xlsx-editor/main/.github/assets/readme-logo-light.svg" alt="XLSX Editor by EigenPal" width="320" height="90" />
    </picture>
  </a>
</p>

# @xlsx-editor.dev/server

The server side of XLSX Editor. It runs on Node.js only. It uses the EigenPal Pro License. See [License](#license).

## Status

The public entry exports no methods. The internal worker can open a workbook, read stored values and commit authorized cell value changes. The browser packages can show these stored values without a server.

## Host access

The host registers documents and sources. A grant names a tenant, a principal, a document, its allowed operations and an expiry time. A connection or external reference in a file cannot grant access.

The server checks the grant again before it publishes or delivers a result. A job keeps the source versions it used. If a source changes, the server refuses publication from the old version. A separate delivery check can still authorize a previous output. It reports whether the inputs remain current.

## Worker checks

The supervisor checks the session owner, queue capacity and resource limits before it accepts a command body. Each active workbook has a separate worker. The supervisor checks limits outside that worker and stops it if cancellation fails. Without verified isolation, the supervisor refuses work.

The following checks use synthetic jobs. Run them from the repository root.

```sh
bun test ./packages/server/src ./scripts/server-isolation
```

The live checks require a Linux host with delegated cgroup v2 controllers and a rootless container runtime. Supply an approved system call profile and its expected SHA-256 digest. The repository does not supply that profile. Run one check at a time.

```sh
for payload in test echo synthetic
do
  bun scripts/server-isolation/live-probe.ts \
    --seccomp "$WORKER_PROFILE" --seccomp-sha256 "$WORKER_PROFILE_SHA256" --payload "$payload" || exit 1
done
```

The checks cover the worker limits, message delivery, cancellation and cleanup. A deferred run gives no evidence. See [the resource profile](../../openspec/changes/server-workbook-calculation/design.md#6-resource-limits-and-failure-containment) for the limits.

## Install

The package is private: it is not published to npm. Import it from a workspace of this repository, after you build the packages with `bun run build:packages`.

`@xlsx-editor.dev/core` is a peer dependency. The server, the adapters, and `@xlsx-editor.dev/editor-api` share one copy of the engine.

## Browser builds

The export map refuses the `browser` condition and each runtime without the `node` condition. A browser or browser worker build that imports this package, directly or through a lazy import, fails to resolve it. `bun run check:server-boundaries` builds the browser demos of both adapters and refuses a module or a reference of this package in their initial and deferred chunks.

## Workbook snapshots

The worker opens one workbook revision in a store. It reads stored values without loading a formula parser or evaluator. Only a trusted host can attach the internal read service to a dedicated supervisor.

The host checks access before it accepts an upload, starts work, publishes a result and delivers it. It checks access again when queued work starts and when a worker restarts. A closed session cannot read another session's pages.

The host receives separate reasons for temporary contention, resource limits and quarantined uploads. A retry of the same input keeps its charges. A replacement with different verified bytes gets its own record. The isolated open study requests extra memory readings. A normal page request does not wait for them.

A page contains at most 4,096 cells and 256 KiB. Each page visits at most 65,536 existing positions. A page can be empty and still have a continuation. Pass its original cursor to the same session until there is no continuation. A cursor must match the revision, generation, sheet and area. The service refuses a page limit too small for one cell.

- An open or a capture is refused as `ambiguous-workbook` when the sheet entries have no single order, for example a sheet entry in a markup-compatibility wrapper. No sheet then gets the position of another sheet.
- A read of a sheet that the store indexes with a problem, such as a duplicate cell or a wrapped cell element, is refused as `unavailable-sheet`. A worksheet with no `x:sheetData`, with two, or with one in a markup-compatibility wrapper is refused in the same way. A read never returns a page that claims to be complete for such a sheet.
- Each formula value is marked `stored`, because the file holds it, and `stale` when a `fullCalcOnLoad` flag asks for calculation or the cell has no stored value. A flag never makes a value current. A flag value can have XML whitespace. A flag in a markup-compatibility wrapper also asks for calculation, because a reader can take that branch.
- The `stale` field of a sheet is the raw request: the workbook flag or the `x:sheetCalcPr` flag of the sheet, whether or not the sheet holds a formula. This flag marks formula cells and array output as `stale`. Report output can also have its own stale state.
- A cell of pivot table output has `derived: 'report'`. A cell inside the range of an array formula or a data table has `derived: 'array'`, except the master cell that holds the formula, which is a formula cell. The marker does not depend on a flag. Pivot table output keeps the rules of its cell and is also `stale` when the report preview finds a reason that the output can be out of date, such as a source edit or an invalid cache, or when the owner of the output is ambiguous. A report in the `unverified` state is stored output that is neither current nor stale. Array output is `stale` when a flag asks for calculation. The report of a sheet is found by its decoded name. A report of the sheet with no readable location owns the whole sheet, so every cell of that sheet is unknown to a run and stale on a read.
- Each value of a page is frozen, so a reader cannot change what a later read shows.
- A value with no single meaning reads as `unknown`. Examples are value content in a markup-compatibility wrapper, a string item with hidden text, and a shared string index when the order of the items is not proven.
- The calculation source reads a formula cell outside a run only from a proof of the same snapshot. Without a proof the reader is `unknown-input`. A proof is refused for a cell that is not a normal or shared formula, for pivot table output, and for a value that is not finite or is too long.
- The output of a pivot table is unknown to a run, also where it holds a formula. A formula cell whose markup-compatibility branches disagree is shown with the formula of its first branch, but a run does not calculate it or read it. The branches agree only when one wrapper holds Choice branches and one Fallback, and each branch holds the same formula. A shared formula child reads the formula of its master, so a child of such a master, or of a master in pivot table output, is not calculated or read either.
- A defined name in a markup-compatibility wrapper makes its name ambiguous in every scope, so a formula that uses it is not calculated. A wrapped list of names makes every name ambiguous.
- One calculation source is made for each snapshot. A shared formula child gets the formula of its master moved to it on first read, once for each snapshot. `work()` reports the moves and their code units. A child whose formula cannot move is unknown.
- A sheet holds at most 256 array formula and data table ranges, and the index checks only the ranges near a cell. The branches of a wrapped master count as one range. A sheet with more ranges is unavailable to a run and refused by a read.

Limitations: a proof layer comes from tests only until the result layer exists. A read lists only existing cells with a value or a formula. A text over 64 KiB of UTF-8 is reported as `too-large` with its length in `codeUnits` only. `codeUnits` counts UTF-16 code units, not bytes.

## Workbook read checks

Run `bun run test:server-calculation --mode pure` for small in-process checks. To verify the worker, first run the [isolation checks](../../scripts/server-limits/README.md). Use the same approved profile and a clean checkout.

```sh
READ_SHA256=$(bun -e "import {profileSha256} from './scripts/server-calculation/profile.ts'; console.log(profileSha256())")
bun scripts/server-isolation/study.ts --kind workbook \
  --seccomp "$WORKER_PROFILE" --seccomp-sha256 "$WORKER_PROFILE_SHA256" \
  --profile-sha256 "$READ_SHA256"
```

Set `RUN` to the output directory from this run. Check both records together.

```sh
bun run test:server-calculation --mode accept \
  --evidence "$RUN/evidence.json" --report "$RUN/report.json"
```

The five cases check stored values, paging, ownership, recovery and access revocation. Recovery must continue the same revision without a second upload. Every open must report zero evaluations. Each run must release its workers and storage.

## Connected edits

The internal service uses a dedicated supervisor with `sessionFormat: 'editable'`. A trusted host calls `attachWorkbookEdits` and supplies read and edit grants. The public package entry has no editing methods.

- An editable session accepts typed `setCellValue` operations on one worksheet, undo and redo. An edit changes the store through a transaction. These commands do not calculate formulas.
- Use the session generation, the next request ID and the last confirmed revision. A change advances the revision. A successful command with no change still consumes its ID.
- The worker prepares the change. The host checks permission again before the supervisor writes the command and receipt together. A reply can confirm a change only after storage synchronization and worker confirmation.
- After `uncertain`, retry the same command with the same ID. A duplicate returns its receipt. A different command cannot reuse the ID. An expired ID requires resynchronization.
- A `write-capacity` refusal leaves the last confirmed revision available for reads. The supervisor reserves room for the durable record and for replay. It keeps the original journal during eviction. A worker restart restores the original workbook and replays its commands, including undo and redo.
- The journal covers worker loss while the supervisor runs. It cannot restore a session after supervisor process loss. The host must accept responsibility for retained changes before a session releases its storage. A receipt does not save a new workbook file.

## Save a copy

Call `save(handle, token, input)` on the editable session. Grant `workbook.read` and `output.deliver` on the same document. Set `revision` to the last confirmed revision. Set a positive `maxOutputBytes` within the supervisor limit. Keep the abort signal active until delivery ends.

- A `plain` save can return an unchanged file. If an edit needs calculation, check the offers on the refusal.
- Results live in the worker. An idle eviction or a restart drops them and keeps the edits. If a calculation of the revision was delivered, the save then returns `calculation-required`, also with no edit. Calculate the workbook again, then save. A calculation of one sheet lets the save complete with `incomplete: true`, without the earlier results of the other sheets.
- Report `calculation-required` to the session's connection bridge with `bridge.observe({ revision, generation: 0 })`. Watches and a reconnected editor then see the loss. Report it before you reply to the client and before any other `await`. The report names no result, so a late one also withdraws a newer result. One new calculation restores that result.
- Use `stale-save` only when a person accepts the old results. Set `unattended` to `true` for background work. This excludes the stale option.
- Grant `workbook.calculate` for `calculate-and-save`. A required calculation can return `calculation-unavailable`. The current worker uses supplied results in tests. It cannot run the evaluator for a save. The same refusal follows a loss of results or a partial calculation, so do not report it to the bridge as a loss. Calculate the workbook, then request a `plain` save.

Check the copy status for incomplete results. Read `chunks` once. Accept the file only after the iteration completes. Discard partial bytes on any error. Call `release()` if you do not read the file. Saving leaves the session and its history in place.

## Connected edit checks

Run `bun run test:server-writer --mode pure` for in-process checks. After the [isolation checks](../../scripts/server-limits/README.md), use a clean checkout and the approved profile.

```sh
WRITE_SHA256=$(bun -e "import {profileSha256} from './scripts/server-calculation/profile.ts'; console.log(profileSha256())")
bun scripts/server-isolation/study.ts --kind writer \
  --seccomp "$WORKER_PROFILE" --seccomp-sha256 "$WORKER_PROFILE_SHA256" \
  --profile-sha256 "$WRITE_SHA256"
```

Set `RUN` to that run's output directory.

```sh
bun run test:server-writer --mode accept \
  --evidence "$RUN/evidence.json" --report "$RUN/report.json"
```

The eight cases check receipts, history, owner refusal, access revocation, worker recovery, unchanged copies, stale saves and history after saving. Recovery must return the committed value and the original receipt.

## Manual calculation checks

Run `bun run test:server-quantity --mode pure` for the synthetic checks. Run both cases together after the [isolation checks](../../scripts/server-limits/README.md). Use a clean checkout and the approved worker profile.

```sh
QUANTITY_SHA256=$(bun -e "import {profileSha256} from './scripts/server-calculation/profile.ts'; console.log(profileSha256())")
bun scripts/server-isolation/study.ts --kind quantity \
  --seccomp "$WORKER_PROFILE" --seccomp-sha256 "$WORKER_PROFILE_SHA256" \
  --profile-sha256 "$QUANTITY_SHA256"
```

Set `RUN` to the output directory from this run.

```sh
bun run test:server-quantity --mode accept \
  --evidence "$RUN/evidence.json" --report "$RUN/report.json"
```

The manual case changes the quantity in B2 from 2 to 4. D2 and D4 become stale until the explicit calculation. The worker evaluates those two cells and reuses D3. The total changes from 31 to 41. A second request and a second reader must cause zero evaluations.

The recovery case removes the worker after the edit. A replacement worker replays the edit and returns the original receipt on retry. Its first calculation must evaluate all three formulas. Both cases check the complete saved copy, undo, redo and reopen. The [calculation trace](../../scripts/server-diagnostics/calculation/README.md) explains the separate in-process checks.

## Formula checks

Run `bun run bench:calc-graph --mode work` for small synthetic examples. Each example must finish at its expected work count and stop one unit below that count. This command makes no timing claim.

Use the [isolated checks](../../scripts/server-limits/README.md) to verify limits, recovery and cleanup first. Run the full calibration only in a clean checkout on that host. Supply the same approved profile and digest as for the worker checks.

```sh
CALC_SHA256=$(bun -e "import {profileSha256} from './scripts/bench/calc-graph/profile.ts'; console.log(profileSha256())")
bun scripts/server-isolation/study.ts --kind formula \
  --seccomp "$WORKER_PROFILE" --seccomp-sha256 "$WORKER_PROFILE_SHA256" \
  --profile-sha256 "$CALC_SHA256"
```

Set `RUN` to the output directory from this run. Check both records before using the results.

```sh
bun run bench:calc-graph --mode accept \
  --evidence "$RUN/evidence.json" --report "$RUN/report.json"
```

The study builds three graphs and runs five calculations. Each workload reaches its own limit. The study measures each workload at one CPU and at one quarter of a CPU. Only the normal pass has a 250 ms target. Repeated operations measure the slowdown. Input preparation and answer checks stay outside the measured operation.

## License

This package uses the EigenPal Pro License. See [LICENSE.md](LICENSE.md). Evaluation is permitted. Production use requires a commercial agreement. Contact [licensing@eigenpal.com](mailto:licensing@eigenpal.com).

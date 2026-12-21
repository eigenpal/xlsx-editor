# Browser cache calibration

The browser cache calibration checks the memory charge of a real editor cache against the memory growth of a headless browser. It follows "Calibrate browser memory" in the [diagnostic contract](../../../openspec/changes/workbook-action-performance/diagnostics.md), task 5.2 of the action performance change.

The cache is `AdvanceCache`, the bounded cache that the HarfBuzz measurer keeps for measured advances. The measurer has no switch that turns its own cache off. So the calibration page keeps a second `AdvanceCache` with the measurer's limit and key form, and fills it with copies of the measurer's answers. Both settings make the same measurer calls in the same order. Only admission to the calibrated cache differs.

To run the calibration, enter this command:

```bash
bun scripts/bench/action-browser/run.ts
```

The run starts 16 browsers, one at a time. Every input is a synthetic text. The page loads only packaged open faces. To print the versioned report, add `--json`. `--help` lists the options and their hard caps.

## What the run checks

1. The reload guard control reloads a page during a session. The session must stop with `page-reloaded`. The page server has no file watcher and no hot update, so a change to a source file during a run cannot reload the page.
2. The measurer check reads texts on the measurer's own cache: cold, reused, in reverse order, and again after eviction. Each answer must equal the advances that the runner reads from the font tables itself. A reused read must return the same array. A read after two full generations must return a new one.
3. The noise phase runs three sessions of each cache setting, in alternating order. Twice the largest difference between sessions of one setting gives the allowance, with a floor of 16 KiB. The run freezes the allowance before any paired check.
4. The paired phase runs enabled and bypassed sessions in ABBA order. At each stage, the growth above the paired bypassed session may not exceed the charge plus the allowance. The stages are fill, repeated reads, a change, eviction twice, invalidation, and disposal. Then two readers share one cache: an entry stays alive after the first release, and the last release frees it. Sessions of one setting in this phase must also differ by no more than the frozen allowance. If they differ by more, the noise phase missed noise, and the calibration is incomplete.
5. The faults must each fail their checks: an uncharged retained buffer larger than the allowance, a listener that keeps a cache after disposal, and a listener that keeps the cache of each reopen cycle.
6. The reopen phase runs 100 cycles of a new measurer and cache, or another multiple of 10, with a sample after each 10 cycles. The memory must level off, and the charge and the listener count must return to zero.

The exit status is 0 only when the calibration is complete, every check passes, and every fault fails its check. It is 1 for a failure or a gap, and 2 for a usage error. A stopped session ends the run with the check `run.stopped`, whose reason is one of `FAILURE_CODES` in `calibration.ts`. A reopen cycle that holds fewer entries than it read stops the run with `reopen-idle`. A browser, session or page server that does not close adds the check `run.cleanup`, and it never hides the failure before it. On the command line, a failure prints only its code, after the code of any failure before it: no browser message, path, or stack trace.

## The report

The report (`report.ts`, version 2) keeps every reading of the run: each stage of each session, both shared entry releases, and each reopen sample. A reading holds the used heap, the array buffer storage, the listeners, the DOM nodes, the documents, the process peak, and the charge of the page state at that sample.

The validator refuses a run outside the caps (`CAPS` in `calibration.ts`) before it builds any list from the numbers of the report. Each check must have a known id and one of the reasons of that id. A calibrated report must hold exactly the required checks, every sample and read record of the run, and a detected fault with its witnesses. The validator then derives every check again from the report's own readings and read counts (`derive.ts`), with the runner's own functions. It refuses a calibrated report whose readings do not give its checks.

## The charge method

`CHARGE_METHOD` in `calibration.ts` gives the charge of one entry: the object part, the key string, and the payload, plus the two maps of the cache by their capacity. Its constants come from paired, equally warmed sessions in a browser whose heap stores pointers in 4 bytes. Each run measures again, and the report records the browser version.

A frozen allowance file (`--allowance`) is a small regular file that `--write-allowance` wrote. The run reads it only for the same charge method, allowance rule, browser version and workload: text length, entries, cache limit and key length. Its value must be exactly what the rule gives for its recorded noise, within the caps of the rule. Any other file stops the run with `allowance-invalid`.

The engine stores equal string keys once. A key equal to another holder's key shares its storage until that holder drops it. The calibration page gives its keys their own content, so the charge of each key applies from its admission.

## Diagnostics

To see the heap growth by constructor of one fill, in a separate run with no verdict, enter this command:

```bash
bun scripts/bench/action-browser/run.ts --heap-summary
```

Constructor totals cannot show ownership or the full retained size. The run prints them on stderr only, and it saves no snapshot.

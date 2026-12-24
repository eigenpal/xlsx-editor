import { spawnSync } from 'node:child_process';
import {
  affectedSubjects,
  buildInventory,
  compareCoverage,
  revisionTree,
  stagedTree,
  subjectsOf,
  workingTree,
  type FactCache,
  type Inventory,
  type OutcomeEvidence,
} from '../action-inventory/index.ts';
import { currentEvidence } from './current.ts';
import type { Options } from './options.ts';
import { needsPage, priorEvidence } from './prior.ts';
import { inspectedRecords } from './reviewed.ts';
import { READ_INPUTS } from './watch.ts';
import { checkWork } from './work.ts';

function baseline(root: string, revision: string, cache: FactCache): Inventory | undefined {
  try {
    return buildInventory(revisionTree(root, revision), { cache });
  } catch {
    // The local outcome checks must still run if the base is unavailable.
    return undefined;
  }
}

// A changed binding needs a real dispatch. Keep ordinary edits and the watch
// loop small. The watcher still fails an unverified change and names the full
// command. It never gives credit for records copied from a previous run.
export function needsBrowser(head: Inventory, base: Inventory | undefined, options: Options) {
  if (options.browser) return true;
  if (!base || options.mode !== '--reads' || process.env.XLSX_WATCH_CHILD === '1') return false;
  const changed = (current: Inventory, prior: Inventory) => {
    const previous = subjectsOf(prior);
    for (const site of subjectsOf(current).values()) {
      if (site.adapters.some(needsPage) && previous.get(site.id)?.fingerprint !== site.fingerprint)
        return true;
    }
    return false;
  };
  return changed(head, base) || changed(base, head);
}

// A different staged input could silently remove a test, change a fixture or
// point the command at a different script. Do not pair those bytes with live work.
export function stagedInputsMatch(root: string) {
  const opts = { cwd: root, encoding: 'utf8' as const, maxBuffer: 1024 * 1024 };
  const tracked = spawnSync(
    'git',
    ['diff', '--quiet', '--no-ext-diff', '--', ...READ_INPUTS],
    opts
  );
  if (tracked.status !== 0) return false;
  const added = spawnSync(
    'git',
    ['ls-files', '--others', '--exclude-standard', '-z', '--', ...READ_INPUTS],
    opts
  );
  return added.status === 0 && !added.stdout;
}

export async function inspectReads(root: string, options: Options) {
  const cache: FactCache = new Map();
  const base = baseline(root, options.base, cache);
  const current = buildInventory(workingTree(root), { cache });
  const head = options.staged ? buildInventory(stagedTree(root), { cache }) : current;
  const matches =
    !options.staged ||
    (head.treeDigest === current.treeDigest && current.complete && stagedInputsMatch(root));
  const browser = matches && needsBrowser(head, base, options);
  const prior = base ? priorEvidence(root, base.revision, true) : undefined;
  // Keep the prior identities of deleted routes and consumers, even in watch mode.
  // An unchanged adapter that we did not run must get no credit from its old records.
  const subjects = subjectsOf(head);
  const baseEvidence = browser
    ? prior
    : prior?.filter((r) => !needsPage(r.adapter) || !subjects.has(r.subject.id));
  const errors: string[] = [];
  const evidence: OutcomeEvidence[] = [];
  const omissions: string[] = [];
  const work = await checkWork(root, options);
  const active = currentEvidence(current, work.report);
  if (!matches) {
    errors.push('The staged input differs from the executed source. Check each partial change.');
  } else {
    evidence.push(...active.records);
    errors.push(...active.errors);
    // The server owners include local lifecycle cases. Run them together with their
    // worker checks even when the editor bindings need no browser dispatch.
    const { runChecks: isolation } = await import('../action-owners/isolation/index.ts');
    const { runChecks: supervisor } = await import('../action-owners/supervisor/index.ts');
    const { runChecks: workbookRead } =
      await import('../action-owners/workbook-read/session-checks.ts');
    const { runChecks: workbookWrite } = await import('../action-owners/workbook-write/index.ts');
    const { runChecks: workbookSave } = await import('../action-owners/workbook-save/index.ts');
    for (const run of [isolation, supervisor, workbookRead, workbookWrite, workbookSave]) {
      const checked = await run(head, true);
      evidence.push(...checked.records);
      errors.push(...checked.errors);
    }
    const { runChecks: files } = await import('../action-owners/files/index.ts');
    const fileChecks = await files(head, browser);
    evidence.push(...fileChecks.records);
    errors.push(...fileChecks.errors);
    const { runChecks: reports } = await import('../action-owners/reports/index.ts');
    const reportChecks = await reports(head, browser);
    evidence.push(...reportChecks.records);
    errors.push(...reportChecks.errors);
    const { runChecks: drawings } = await import('../action-owners/drawings/index.ts');
    const drawingChecks = await drawings(head, browser);
    evidence.push(...drawingChecks.records);
    errors.push(...drawingChecks.errors);
    const { runChecks: calcFlag } = await import('../action-owners/calc-flag/index.ts');
    const calcFlagChecks = await calcFlag(head, browser);
    evidence.push(...calcFlagChecks.records);
    errors.push(...calcFlagChecks.errors);
    const { runChecks: replacement } =
      await import('../action-owners/formula-replacement/index.ts');
    const replacementChecks = replacement(head, browser);
    evidence.push(...replacementChecks.records);
    errors.push(...replacementChecks.errors);
    const { runChecks: tableOps } = await import('../action-owners/table-ops/index.ts');
    const tableOpChecks = await tableOps(head, browser);
    evidence.push(...tableOpChecks.records);
    errors.push(...tableOpChecks.errors);
    const { runChecks: reads } = await import('../action-owners/connection-reads/index.ts');
    const readChecks = await reads(head, browser);
    evidence.push(...readChecks.records);
    errors.push(...readChecks.errors);
    const { runChecks: lifecycle } = await import('../action-owners/connection-lifecycle/index.ts');
    const lifetimeChecks = await lifecycle(head, browser);
    evidence.push(...lifetimeChecks.records);
    errors.push(...lifetimeChecks.errors);
    const { runChecks: connectedDialog } =
      await import('../action-owners/connection-dialog/index.ts');
    const connectedDialogChecks = connectedDialog(head, browser);
    evidence.push(...connectedDialogChecks.records);
    errors.push(...connectedDialogChecks.errors);
    // The number format dialog routes run in a browser, one adapter at a time, before the route
    // suite starts its own page servers on the same ports.
    const { runChecks: formatDialog } = await import('../action-owners/format-dialog/index.ts');
    const formatChecks = await formatDialog(head, browser);
    evidence.push(...formatChecks.records);
    errors.push(...formatChecks.errors);
    // A double-click on the grid runs in a browser too, on the same page servers, one at a time.
    const { runChecks: doubleClick } = await import('../action-owners/grid-double-click/index.ts');
    const doubleClickChecks = await doubleClick(head, browser);
    evidence.push(...doubleClickChecks.records);
    errors.push(...doubleClickChecks.errors);
    // The table dialog: its model on every call, and with `browser` its adapter parts in a child
    // process with its own DOM and its routes in a browser, on ports of its own.
    const { runChecks: tableDialog } = await import('../action-owners/table-dialog/index.ts');
    const tableDialogChecks = await tableDialog(head, browser);
    evidence.push(...tableDialogChecks.records);
    errors.push(...tableDialogChecks.errors);
    const { runChecks: saveKeys } = await import('../action-owners/save-keys/index.ts');
    const keyChecks = await saveKeys(head, browser);
    evidence.push(...keyChecks.records);
    errors.push(...keyChecks.errors);
    const { runChecks: commands } = await import('../action-owners/commands/index.ts');
    const commandChecks = await commands(head, browser);
    evidence.push(...commandChecks.records);
    errors.push(...commandChecks.errors);
    // The grid clipboard, press and context menu routes, `attach` and `setMode`: a group of its
    // own, so no input of another owner changes. Its core checks run on every call, and its
    // adapter hosts only with `browser`, each in a child process with its own DOM.
    const { runChecks: clipboard } = await import('../action-owners/clipboard/index.ts');
    const clipboardChecks = await clipboard(head, browser);
    evidence.push(...clipboardChecks.records);
    errors.push(...clipboardChecks.errors);
    // The cell text changes: the stored value and the string item of a cell, the number format
    // dialog preview, and the cell editor dispose. A group of its own, as the clipboard group is:
    // its core checks run on every call, and its adapter hosts only with `browser`, each in a
    // child process with its own DOM.
    const { runChecks: cellText } = await import('../action-owners/cell-text/index.ts');
    const cellTextChecks = await cellText(head, browser);
    evidence.push(...cellTextChecks.records);
    errors.push(...cellTextChecks.errors);
    // The size watch of the toolbar and the menu bar. A group of its own: its adapter hosts run
    // only with `browser`, each in a child process with its own DOM and a model of a frame.
    const { runChecks: barWatch } = await import('../action-owners/bar-watch/index.ts');
    const barWatchChecks = await barWatch(head, browser);
    evidence.push(...barWatchChecks.records);
    errors.push(...barWatchChecks.errors);
    // The readers that keep hidden rows and columns out of a command: core checks only.
    const { runChecks: hiddenCells } = await import('../action-owners/hidden-cells/index.ts');
    const hiddenCellChecks = await hiddenCells(head, browser);
    evidence.push(...hiddenCellChecks.records);
    errors.push(...hiddenCellChecks.errors);
    // The submenus of the menu bar. A group of its own: the listeners of the panel placement run on
    // every call, and its adapter hosts only with `browser`, each in child processes of its own.
    const { runChecks: submenu } = await import('../action-owners/submenu/index.ts');
    const submenuChecks = await submenu(head, browser);
    evidence.push(...submenuChecks.records);
    errors.push(...submenuChecks.errors);
    // The keyboard return of the toolbar: its presses, its popups and its number format dialog. A
    // group of its own: the press listener runs on every call, and its adapter hosts only with
    // `browser`, each in child processes of its own.
    const { runChecks: toolbarFocus } = await import('../action-owners/toolbar-focus/index.ts');
    const toolbarFocusChecks = await toolbarFocus(head, browser);
    evidence.push(...toolbarFocusChecks.records);
    errors.push(...toolbarFocusChecks.errors);
    // The caret line of the formula bar's content field. A group of its own: its adapter hosts run
    // only with `browser`, each in a child process with its own DOM and a model of the field.
    const { runChecks: fieldCaret } = await import('../action-owners/field-caret/index.ts');
    const fieldCaretChecks = await fieldCaret(head, browser);
    evidence.push(...fieldCaretChecks.records);
    errors.push(...fieldCaretChecks.errors);
    // The selection totals: the core reads run on every call, and the press on the totals in each
    // adapter only with `browser`, each host in a child process with its own DOM.
    const { runChecks: totals } = await import('../action-owners/selection-totals/index.ts');
    const totalsChecks = await totals(head, browser);
    evidence.push(...totalsChecks.records);
    errors.push(...totalsChecks.errors);
    // The number formats that a calculation at displayed precision reads: server checks only.
    const { runChecks: precision } = await import('../action-owners/displayed-precision/index.ts');
    const precisionChecks = await precision(head, browser);
    evidence.push(...precisionChecks.records);
    errors.push(...precisionChecks.errors);
    // The live help of an open formula edit: the listeners and the sheet change run on every call,
    // and the grid gestures, the keys and the function list of each adapter only with `browser`,
    // each host in a child process with its own DOM and a model of the field.
    const { runChecks: formulaDraft } = await import('../action-owners/formula-draft/index.ts');
    const formulaDraftChecks = await formulaDraft(head, browser);
    evidence.push(...formulaDraftChecks.records);
    errors.push(...formulaDraftChecks.errors);
    // The commands during an open formula edit: the reads of a toolbar slot and `focus` run on every
    // call, and Undo and Redo of the Edit menu and the double-click on a sheet tab of each adapter
    // only with `browser`. Each runtime has child processes with their own DOM, and no port.
    const { runChecks: formulaCommands } =
      await import('../action-owners/formula-commands/index.ts');
    const formulaCommandChecks = await formulaCommands(head, browser);
    evidence.push(...formulaCommandChecks.records);
    errors.push(...formulaCommandChecks.errors);
    // The height of the formula bar's content field: the Escape listener of a drag runs on every
    // call, and the control and the keys of the field in each adapter only with `browser`, each
    // host in a child process with its own DOM and no layout.
    const { runChecks: formulaHeight } = await import('../action-owners/formula-height/index.ts');
    const formulaHeightChecks = await formulaHeight(head, browser);
    evidence.push(...formulaHeightChecks.records);
    errors.push(...formulaHeightChecks.errors);
  }
  if (browser) {
    const { browserEvidence } = await import('./browser-evidence.ts');
    const dispatched = await browserEvidence(root, head);
    evidence.push(...dispatched.records);
    errors.push(...dispatched.errors);
    omissions.push(...dispatched.gaps);
  } else {
    omissions.push('browser-routes');
  }
  const impact = affectedSubjects(base, head);
  const reviewed = inspectedRecords(root, browser, evidence, prior);
  errors.push(...reviewed.errors);
  const comparison = compareCoverage({
    head,
    ...(base && { base }),
    ...(baseEvidence && { baseEvidence }),
    evidence,
    exemptions: reviewed.exemptions,
    now: new Date().toISOString().slice(0, 10),
  });
  const verdict = work.failed || errors.length ? 'fail' : comparison.verdict;
  const report = {
    ...comparison,
    verdict,
    impact,
    exemptions: reviewed.exemptions,
    evidence,
    warnings: head.warnings,
    skipped: head.skipped,
    checks: work.report.cases.map((row) => row.case),
    omissions,
    work: work.review.summary,
    errors,
  };
  return { report, diagnostics: work.diagnostics, failed: verdict !== 'pass' };
}

export function describeReads(
  { report }: Awaited<ReturnType<typeof inspectReads>>,
  options: Options
) {
  const lines = [
    [
      report.verdict,
      report.head.revision,
      report.head.treeDigest.slice(0, 12),
      'against',
      report.base.status === 'available' ? report.base.revision : 'unknown',
      'base evidence',
      report.baseEvidence,
    ].join(' '),
    report.checks.join(', '),
    report.evidence.length + ' checks, ' + report.impact.ids.length + ' affected sites',
    Object.entries(report.totals)
      .map(([name, n]) => n + ' ' + name)
      .join(', '),
    'Omitted ' + (report.omissions.join(', ') || 'none'),
    ...report.errors,
  ];
  for (const found of report.findings) {
    const owner = report.subjects.find((s) => s.id === found.subject)?.owner ?? '';
    lines.push(
      [found.severity, found.code, found.subject, owner, found.detail ?? ''].join(' ').trimEnd()
    );
  }
  if (options.mode !== '--reads') {
    for (const s of report.subjects) {
      if ((options.mode === '--coverage') !== (s.kind === 'route')) continue;
      lines.push(
        [s.status, s.id, s.owner, s.checks.join(','), s.missing.join(',')].join(' ').trimEnd()
      );
    }
    for (const warning of report.warnings) lines.push('warning ' + warning.id);
  }
  if (report.verdict !== 'pass') {
    if (report.omissions.includes('browser-routes')) {
      lines.push(
        'Run browser checks with bun run bench:actions --coverage --browser --list --base ' +
          options.base
      );
    }
    const mode =
      options.mode === '--reads'
        ? 'check:reads' + (options.staged ? ' --staged' : '')
        : 'bench:actions ' + options.mode + ' --list' + (options.browser ? ' --browser' : '');
    lines.push('Reproduce with bun run ' + mode + ' --base ' + options.base);
  }
  return lines.join('\n');
}

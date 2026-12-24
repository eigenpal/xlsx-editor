// The faults of the formula command probe. A fault run loads the same sources with one small error
// in their text, such as an Undo that skips the step of the open formula. The module text changes
// in memory, in the fault process alone. No file changes, and the checked run loads the sources as
// they are. Each patch must find its text exactly once: a changed source fails the probe until its
// patch follows.

import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import type { BunPlugin } from 'bun';
import type { Runtime } from '../submenu/subjects.ts';

/**
 * Errors of the core sources:
 * - `noStep`: Undo and Redo of a slot skip the open formula and act on the workbook history.
 * - `noHistory`: the slot state does not see the steps of the open formula.
 * - `stateOff`, `stateAny`: the pick reads the number format list as disabled, or as enabled.
 * - `keepChanged`: a pick of the shown format ignores the changed text of the open edit.
 * - `noStyles`: the pick reads no number format of the workbook.
 * - `noFocus`: `focus` does nothing. `toGrid`: it always takes the grid. `noBar`: it does not see
 *   the formula bar field of the open edit.
 *
 * Errors of the adapter sources:
 * - `noPress`: the row of the menu does nothing. `anyRow`: a disabled row runs.
 * - `noDouble`: the double-click does nothing. `anyRename`: it renames where the rename is disabled.
 * - `noWait`: it commits a formula that waits for a reference.
 * - `noMenu`: the right press on a tab opens no menu. `pageMenu`: the menu of the browser opens too.
 * - `overDraft`: the menu opens over a formula that takes cells of the shown sheet.
 * - `anySheet`: it opens for a tab whose sheet a refused edit did not show.
 * - `anyPress`: it opens for the press that ended a rename with a refused name.
 *
 * An error of the check itself:
 * - `modeKept`: the switch to view mode does not run.
 */
const CORE_FAULTS = [
  'noStep',
  'noHistory',
  'stateOff',
  'stateAny',
  'keepChanged',
  'noStyles',
  'noFocus',
  'toGrid',
  'noBar',
] as const;
const HOST_FAULTS = [
  'noPress',
  'anyRow',
  'noDouble',
  'anyRename',
  'noWait',
  'noMenu',
  'pageMenu',
  'overDraft',
  'anySheet',
  'anyPress',
  'modeKept',
] as const;
export const FAULTS = [...CORE_FAULTS, ...HOST_FAULTS] as const;
export type Fault = (typeof FAULTS)[number];

type Patch = readonly [from: string, to: string];
type Files = Readonly<Record<string, readonly Patch[]>>;

const step = (kind: 'undo' | 'redo'): Patch => [
  `return runFormulaStep(editor, '${kind}') ?? editor.${kind}();`,
  `return (fault('noStep') ? undefined : runFormulaStep(editor, '${kind}')) ?? editor.${kind}();`,
];

const CORE: Files = {
  'packages/core/src/editor/toolbar-commands.ts': [
    step('undo'),
    step('redo'),
    ['if (snapshot.formulaHistory) {', `if (snapshot.formulaHistory && !fault('noHistory')) {`],
    [
      `toolbarCommandState(snapshot, 'number.format').enabled &&`,
      `(fault('stateAny') ||
      (toolbarCommandState(snapshot, 'number.format').enabled && !fault('stateOff'))) &&`,
    ],
    ['!editingOf(editor)?.changed &&', `(fault('keepChanged') || !editingOf(editor)?.changed) &&`],
    [
      'return { numberFormat: builtinOrCode(builtin, patch.numberFormat.code, defined) };',
      `const read = fault('noStyles') ? new Map<number, string>() : defined;
  return { numberFormat: builtinOrCode(builtin, patch.numberFormat.code, read) };`,
    ],
  ],
  // A menu can return to the held field before it calls the editor's focus method.
  // Break both paths for the same fault. Keep the normal field and caret checks.
  'packages/core/src/editor/edit-field.ts': [
    [
      'const field = editor.snapshot().editing ? fields.get(editor) : undefined;',
      `const field = editor.snapshot().editing && !fault('noBar') && !fault('toGrid')
        ? fields.get(editor) : undefined;`,
    ],
  ],
  'packages/core/src/editor/xlsx-editor.ts': [
    [
      'focusSurface(openBarOf(this.edits) ?? this.edits.input ?? this.els?.scroller);',
      `if (fault('noFocus')) return;
    if (fault('toGrid')) return focusSurface(this.els?.scroller);
    focusSurface(
      (fault('noBar') ? null : openBarOf(this.edits)) ?? this.edits.input ?? this.els?.scroller
    );`,
    ],
  ],
};

const MENU: readonly Patch[] = [
  [
    `      onClick={() => {
        if (!props.disabled) props.onPress();
      }}
    >
      <span class`,
    `      onClick={() => {
        if (fault('noPress')) return;
        if (!props.disabled || fault('anyRow')) props.onPress();
      }}
    >
      <span class`,
  ],
];

/** The guards of a rename, the same text in both adapters but for the names of the editor. */
const rename = (snapshot: string, editor: string): readonly Patch[] => [
  [
    `if (!stateOf('rename', sheet).enabled) return;`,
    `if (!stateOf('rename', sheet).enabled && !fault('anyRename')) return;`,
  ],
  [
    `if (${snapshot}.snapshot().editing && !choose(sheet)) return;`,
    `if (!fault('noWait') && ${snapshot}.snapshot().editing && !choose(sheet)) return;`,
  ],
  [
    `if (${editor} && !commitForRename(${editor}).ok) return;`,
    `if (${editor} && !(fault('noWait') ? ${editor}.commitEdit() : commitForRename(${editor})).ok)
        return;`,
  ],
];

/** The guards of the tab menu, the same text in both adapters but for the editor and its names. */
const tabMenu = (editor: string, refused: string, sheet: string): readonly Patch[] => [
  [`if (!choose(sheet)) return;`, `if (!choose(sheet) && !fault('anySheet')) return;`],
  [
    `if (${editor} && tabsSlice(${editor}.snapshot()).formulaSheet !== null) return;`,
    `if (${editor} && tabsSlice(${editor}.snapshot()).formulaSheet !== null && !fault('overDraft'))
      return;`,
  ],
  [
    `e.preventDefault();
%// A disabled chartsheet tab takes no menu: none of its actions applies.
%if (${refused} || !${sheet}.worksheet) return;`,
    `if (!fault('pageMenu')) e.preventDefault();
%if (fault('noMenu') || (${refused} && !fault('anyPress')) || !${sheet}.worksheet) return;`,
  ],
];
/** The patches with the indent of the JSX of an adapter in place of each `%`. */
const indented = (spaces: number, patches: readonly Patch[]): readonly Patch[] =>
  patches.map(([from, to]) => {
    const put = (text: string) => text.replaceAll('%', ' '.repeat(spaces));
    return [put(from), put(to)];
  });

const HOST: Readonly<Record<Runtime, Files>> = {
  core: {},
  react: {
    'packages/react/src/menu/parts.tsx': MENU,
    'packages/react/src/SheetTabs.tsx': [
      ...rename('editor?', 'editor'),
      ...indented(14, tabMenu('editor', 'refusedPress.current', 's')),
      [
        'if (!refusedPress.current && s.worksheet) startRename(s.index);',
        `if (!refusedPress.current && s.worksheet && !fault('noDouble')) startRename(s.index);`,
      ],
    ],
  },
  vue: {
    'packages/vue/src/menu/parts.tsx': MENU,
    'packages/vue/src/SheetTabs.tsx': [
      ...rename('ed?', 'ed'),
      ...indented(18, tabMenu('editor.value', 'refusedPress', 'tab')),
      [
        'if (!refusedPress && tab.worksheet) startRename(tab.index);',
        `if (!refusedPress && tab.worksheet && !fault('noDouble')) startRename(tab.index);`,
      ],
    ],
  },
};

const SWITCH = '__formulaCommandsFault';

/** Turn `fault` on in the patched modules, or every fault off. */
export function setFault(fault: Fault | null): void {
  (globalThis as Record<string, unknown>)[SWITCH] = fault;
}

const filesOf = (runtime: Runtime): Files => ({ ...CORE, ...HOST[runtime] });

/** The patched files of `runtime`, from the root of the repository. */
export const patchedFiles = (runtime: Runtime): string[] => Object.keys(filesOf(runtime));

/** The text of `file` with its faults, each off until `setFault`. Throws on drift. */
export function patchSource(runtime: Runtime, file: string, text: string): string {
  const patches = filesOf(runtime)[file];
  if (!patches) throw new Error('no fault for the source');
  let out = text;
  for (const [from, to] of patches) {
    const parts = out.split(from);
    if (parts.length !== 2) throw new Error('a formula command fault does not match the source');
    out = parts.join(to);
  }
  return `${out}
function fault(name: string): boolean {
  return (globalThis as Record<string, unknown>).${SWITCH} === name;
}
`;
}

const ROOT = join(import.meta.dir, '../../../..');

/** Loads the patched files of `runtime` in place of the sources. Tells whether it loaded all. */
export function faultPlugin(runtime: Runtime): { plugin: BunPlugin; loaded(): boolean } {
  const files = new Map(patchedFiles(runtime).map((file) => [join(ROOT, file), file]));
  const loaded = new Set<string>();
  const names = [...files.values()].map((f) => f.slice(f.lastIndexOf('/') + 1).replace('.', '\\.'));
  return {
    loaded: () => loaded.size === files.size,
    plugin: {
      name: 'formula-commands-faults',
      setup(build) {
        build.onLoad({ filter: new RegExp(`[\\\\/](?:${names.join('|')})$`) }, ({ path }) => {
          const file = files.get(path);
          const text = readFileSync(path, 'utf8');
          const loader = path.endsWith('.tsx') ? 'tsx' : 'ts';
          if (!file) return { contents: text, loader };
          loaded.add(file);
          return { contents: patchSource(runtime, file, text), loader };
        });
      },
    },
  };
}

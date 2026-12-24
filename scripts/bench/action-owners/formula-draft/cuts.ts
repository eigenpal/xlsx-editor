// The cuts of the key guards, and of the call that keeps a closed list closed (`cases.ts`). A key
// binding that names no key has only its position in the handler as an ID, and one listener runs all
// of them. So a dead listener cannot tell which binding a check observes. A cut takes out one call,
// or one part of a guard, and leaves the rest of the handler: a check that still gives its answer is
// not about that call.
//
// The module text changes in memory, in the cut process alone (`probe.ts`). No file changes, and
// the checked run loads the sources as they are. Each patch must find its text exactly once: a
// changed source fails the probe until its patch follows.

import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import type { BunPlugin } from 'bun';

/** The cuts, by the key of the subject whose call each one takes out (`subjects.ts`). */
export const CUTS = {
  'cell-show': [
    // The cell editor does not bring its cell back.
    'reveal',
  ],
  'cell-arrow': [
    // An arrow key that commits is taken, and commits nothing.
    'arrowCommit',
  ],
  'cell-guards': [
    // F6 commits nothing.
    'f6Commit',
    // F6 leaves the editor also when its commit is refused.
    'f6Refusal',
    // A key that commits is not held for a cell out of the window.
    'hold',
    // An arrow key commits after F2 too.
    'arrowMode',
    // Control+E acts in a text that is no formula.
    'formulaOnly',
  ],
  'shown-pick': [
    // The draft does not show the cell of a picked reference.
    'showPicked',
  ],
  'list-caret': [
    // An arrow key in the open list, or in a refused formula, does not keep the caret keys.
    'keepCaret',
  ],
  'draft-guards': [
    // The draft takes no history key.
    'stepHistory',
    // The arrow keys pick no cell.
    'pickArrow',
    // Tab does not insert the range above the active cell.
    'insertRange',
    // F1 hides no help.
    'help',
    // F4 changes no marker.
    'markers',
    // The draft does not see that the editor is out of the window.
    'unseen',
    // The draft does not see that a commit refused the text.
    'stops',
    // The field leaves Escape to the editor.
    'escapePick',
  ],
  'escape-guards': [
    // Escape keeps the range from the last drag.
    'keepRange',
    // Escape does not put back the repeated references.
    'stopRepeats',
    // Escape cannot hide the suggested formula.
    'dismissColumn',
  ],
  'formula-keys': [
    // A worksheet key leaves the current sheet in place.
    'visitSheet',
    // The draft does not choose the repeated references.
    'chooseRepeats',
    // Control+E does not change what the arrow keys do.
    'switchArrows',
  ],
  'offer-fix': [
    // The key finds no offer to take.
    'offerFix',
  ],
  'offer-stop': [
    // A key that the offer used goes on to the field.
    'offerStop',
  ],
  'offer-key': [
    // The offer gets no key.
    'offerKey',
  ],
  // The key has a name here, but one handler also takes it and reads the draft again.
  'escape-list-dismiss': [
    // The draft does not note the text whose list Escape closed.
    'dismiss',
  ],
} as const;
export type Cut = (typeof CUTS)[keyof typeof CUTS][number];

type Patch = readonly [from: string, to: string];
const SOURCES: Readonly<Record<string, readonly Patch[]>> = {
  'packages/core/src/editor/cell-editor.ts': [
    [
      'if (this.#hooks.commit(this.input.value, null)) return;',
      `if (!cut('f6Commit') && (this.#hooks.commit(this.input.value, null) || cut('f6Refusal')))
        return;`,
    ],
    ['      this.#hooks.reveal();', `      if (!cut('reveal')) this.#hooks.reveal();`],
    [
      '!this.#composing && this.#commits(e)) {',
      `!this.#composing && !cut('hold') && this.#commits(e)) {`,
    ],
    [
      'this.#hooks.commit(this.input.value, arrow);',
      `if (!cut('arrowCommit')) this.#hooks.commit(this.input.value, arrow);`,
    ],
    [
      `return arrow && this.mode === 'enter' &&`,
      `return arrow && (cut('arrowMode') || this.mode === 'enter') &&`,
    ],
    [
      `if (asks === 'switch' && this.input.value.startsWith('='))`,
      `if (asks === 'switch' && (cut('formulaOnly') || this.input.value.startsWith('=')))`,
    ],
  ],
  'packages/core/src/editor/formula-draft.ts': [
    [
      "if (e.key === 'Tab' && this.#rangeTab(field, e.repeat)) take(e);",
      "if (!cut('insertRange') && e.key === 'Tab' && this.#rangeTab(field, e.repeat)) take(e);",
    ],
    [
      'if (history && this.#stepHistory(field, history))',
      `if (!cut('stepHistory') && history && this.#stepHistory(field, history))`,
    ],
    [
      'if (picks && this.#arrows.act(field, picks)) return take(e);',
      `if (!cut('pickArrow') && picks && this.#arrows.act(field, picks)) return take(e);`,
    ],
    [
      'if (!MODIFIERS.has(e.key)) this.#showPicked(field);',
      `if (!cut('showPicked') && !MODIFIERS.has(e.key)) this.#showPicked(field);`,
    ],
    [
      `const unseen = field.hasAttribute('data-offscreen') && !this.#standIn.shows(field);`,
      `const unseen = !cut('unseen') && field.hasAttribute('data-offscreen') && !this.#standIn.shows(field);`,
    ],
    ['this.#refusal.stops(field.value);', `(!cut('stops') && this.#refusal.stops(field.value));`],
    ['this.#edits.field?.keepCaret();', `if (!cut('keepCaret')) this.#edits.field?.keepCaret();`],
    [
      'this.#choices.dismiss(field.value);',
      `if (!cut('dismiss')) this.#choices.dismiss(field.value);`,
    ],
    [
      `if (e.key === 'F1' && this.#menu.toggleHelp(e.repeat)) return take(e);`,
      `if (!cut('help') && e.key === 'F1' && this.#menu.toggleHelp(e.repeat)) return take(e);`,
    ],
    [
      'if (this.#escapePick(field, e, at))',
      "if (!cut('escapePick') && this.#escapePick(field, e, at))",
    ],
    ['!this.#repeats.stop(field)', "(cut('stopRepeats') || !this.#repeats.stop(field))"],
    [
      '!this.#menu.dismissColumn(e.repeat)',
      "(cut('dismissColumn') || !this.#menu.dismissColumn(e.repeat))",
    ],
    [
      '!this.#history.canRetract(field, this.#live)',
      "(cut('keepRange') || !this.#history.canRetract(field, this.#live))",
    ],
    ['!this.#surface?.cycle(asks)', "(cut('visitSheet') || !this.#surface?.cycle(asks))"],
    [
      '!this.#repeats.choose(field, opened)',
      `(cut('chooseRepeats') || !this.#repeats.choose(field, opened))`,
    ],
    [
      `asks === 'repeats' || this.#arrows.act(field, asks)`,
      `asks === 'repeats' || (!cut('switchArrows') && this.#arrows.act(field, asks))`,
    ],
    ['if (this.#toggle(field)) take(e);', `if (!cut('markers') && this.#toggle(field)) take(e);`],
  ],
  'packages/core/src/editor/formula-closing-offer.ts': [
    [
      'if (!composesKey(e, this.#edits.composing) && this.#key(e)) take(e);',
      `if (!composesKey(e, this.#edits.composing) && !cut('offerKey') && this.#key(e))
        if (!cut('offerStop')) take(e);`,
    ],
    [
      `const fix = this.#fix();
    if (!e.repeat && fix) {`,
      `const fix = cut('offerFix') ? null : this.#fix();
    if (!e.repeat && fix) {`,
    ],
  ],
};

const SWITCH = '__formulaDraftCut';

/** Turn `cut` on in the patched modules, or every cut off. */
export function setCut(cut: Cut | null): void {
  (globalThis as Record<string, unknown>)[SWITCH] = cut;
}

/** The patched files, from the root of the repository. */
export const patchedFiles = (): string[] => Object.keys(SOURCES);

/** The text of `file` with its cuts, each off until `setCut`. Throws on drift. */
export function patchSource(file: string, text: string): string {
  const patches = SOURCES[file];
  if (!patches) throw new Error('no cut for the source');
  let out = text;
  for (const [from, to] of patches) {
    const parts = out.split(from);
    if (parts.length !== 2) throw new Error('a formula draft cut does not match the source');
    out = parts.join(to);
  }
  return `${out}
function cut(name: string): boolean {
  return (globalThis as Record<string, unknown>).${SWITCH} === name;
}
`;
}

const ROOT = join(import.meta.dir, '../../../..');

/** Loads the patched files in place of the sources. Tells whether it loaded them all. */
export function cutPlugin(): { plugin: BunPlugin; loaded(): boolean } {
  const files = new Map(patchedFiles().map((file) => [join(ROOT, file), file]));
  const loaded = new Set<string>();
  const names = [...files.values()].map((f) => f.slice(f.lastIndexOf('/') + 1).replace('.', '\\.'));
  return {
    loaded: () => loaded.size === files.size,
    plugin: {
      name: 'formula-draft-cuts',
      setup(build) {
        build.onLoad({ filter: new RegExp(`[\\\\/](?:${names.join('|')})$`) }, ({ path }) => {
          const file = files.get(path);
          const text = readFileSync(path, 'utf8');
          if (!file) return { contents: text, loader: 'ts' };
          loaded.add(file);
          return { contents: patchSource(file, text), loader: 'ts' };
        });
      },
    },
  };
}

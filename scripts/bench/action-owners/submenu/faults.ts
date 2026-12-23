// The faults of the submenu probe. A fault run mounts the same adapter with one small error in the
// text of its menu parts, such as a press that closes a panel that hover opened. The module text
// changes in memory, in the fault process alone. No file changes, and the checked run loads the
// sources as they are. Each patch must find its text exactly once: a changed source fails the
// probe until its patch follows.

import { readFileSync } from 'node:fs';
import type { BunPlugin } from 'bun';
import type { Host } from './subjects.ts';

/**
 * - `noPress`, `noEnter`, `noLeave`, `noKey`: the handler does nothing.
 * - `toggle`: a press closes a panel that hover opened.
 * - `anyPointer`: a touch and a pen hover as a mouse does.
 * - `keepFocus`: a submenu that closes leaves the focus in its hidden panel.
 * - `anyState`: a row whose rows are all disabled opens.
 * - `hoverKey`: a key does not move the focus into a panel that shows already.
 * - `keyHolds`: a key on a panel that hover opened keeps it as a press does.
 * - `ltrKey`: the key that opens a submenu ignores a right to left bar.
 * - `noClose`: a submenu does not close the other open submenu of its panel.
 * - `keepPlace`: the placement of a panel does not stop.
 * - `earlyStop`: the placement of a panel stops at once.
 * - `keepOpen`: no source error. The menu stays open while the check needs it closed.
 */
export const FAULTS = [
  'noPress',
  'noEnter',
  'noLeave',
  'noKey',
  'toggle',
  'anyPointer',
  'keepFocus',
  'anyState',
  'hoverKey',
  'keyHolds',
  'ltrKey',
  'noClose',
  'keepPlace',
  'earlyStop',
  'keepOpen',
] as const;
export type Fault = (typeof FAULTS)[number];

type Patch = readonly [from: string, to: string];

const KEYS = `e.key === openKey || e.key === 'Enter' || e.key === ' '`;
const SHARED: readonly Patch[] = [
  [`if (${KEYS}) {`, `if (!fault('noKey') && (${KEYS})) {`],
  [
    'row.focus({ preventScroll: true });',
    `if (!fault('keepFocus')) row.focus({ preventScroll: true });`,
  ],
];

const PATCHES: Readonly<Record<Host, readonly Patch[]>> = {
  react: [
    ...SHARED,
    [
      `(e) => e.pointerType === 'mouse' && show('hover')`,
      `(e) => !fault('noEnter') && (fault('anyPointer') || e.pointerType === 'mouse') && show('hover')`,
    ],
    [
      `(e) => e.pointerType === 'mouse' && close()`,
      `(e) => !fault('noLeave') && (fault('anyPointer') || e.pointerType === 'mouse') && close()`,
    ],
    [
      `() => (open === 'held' ? close() : show('held'))`,
      `() => fault('noPress') || ((fault('toggle') ? open : open === 'held') ? close() : show('held'))`,
    ],
    ['(rows.isEnabled ? setOpen(how)', `(fault('anyState') || rows.isEnabled ? setOpen(how)`],
    [
      'if (open && rows.isEnabled) focusMenuPanelEdge(',
      `if (open && rows.isEnabled) fault('hoverKey') || focusMenuPanelEdge(`,
    ],
    [`show(open || 'held');`, `show(fault('keyHolds') ? 'held' : open || 'held');`],
    [`= bar?.rtl ? 'ArrowLeft'`, `= bar?.rtl && !fault('ltrKey') ? 'ArrowLeft'`],
    [
      'return placeMenuPanel(node, { submenu, close: props.onClose, ...(prefer ? { prefer } : {}) });',
      `const stop = placeMenuPanel(node, {
        submenu,
        ...(fault('noClose') ? {} : { close: props.onClose }),
        ...(prefer ? { prefer } : {}),
      });
      if (fault('earlyStop')) stop();
      return fault('keepPlace') ? undefined : stop;`,
    ],
  ],
  vue: [
    ...SHARED,
    [
      `(e: PointerEvent) => e.pointerType === 'mouse' && show('hover')`,
      `(e: PointerEvent) => !fault('noEnter') && (fault('anyPointer') || e.pointerType === 'mouse') && show('hover')`,
    ],
    [
      `(e: PointerEvent) => e.pointerType === 'mouse' && close()`,
      `(e: PointerEvent) => !fault('noLeave') && (fault('anyPointer') || e.pointerType === 'mouse') && close()`,
    ],
    [
      `() => (open.value === 'held' ? close() : show('held'))`,
      `() => fault('noPress') || ((fault('toggle') ? open.value : open.value === 'held') ? close() : show('held'))`,
    ],
    [
      '(rows.enabled ? (open.value = how)',
      `(fault('anyState') || rows.enabled ? (open.value = how)`,
    ],
    [
      '() => props.focusEdge?.current],',
      `() => (fault('hoverKey') ? null : props.focusEdge?.current)],`,
    ],
    [`show(open.value || 'held');`, `show(fault('keyHolds') ? 'held' : open.value || 'held');`],
    [`= bar?.rtl.value ? 'ArrowLeft'`, `= bar?.rtl.value && !fault('ltrKey') ? 'ArrowLeft'`],
    [
      'onCleanup(placeMenuPanel(node, { submenu, close, ...prefer }));',
      `const stop = placeMenuPanel(node, {
          submenu,
          ...(fault('noClose') ? {} : { close }),
          ...prefer,
        });
        if (fault('earlyStop')) stop();
        if (!fault('keepPlace')) onCleanup(stop);`,
    ],
  ],
};

const SWITCH = '__submenuFault';

/** Turn `fault` on in the patched module, or every fault off. */
export function setFault(fault: Fault | null): void {
  (globalThis as Record<string, unknown>)[SWITCH] = fault;
}

/** The menu parts of `host` with every fault, each off until `setFault`. Throws on drift. */
export function patchParts(host: Host, text: string): string {
  let out = text;
  for (const [from, to] of PATCHES[host]) {
    const parts = out.split(from);
    if (parts.length !== 2) throw new Error('a submenu fault does not match the source');
    out = parts.join(to);
  }
  return `${out}
function fault(name: string): boolean {
  return (globalThis as Record<string, unknown>).${SWITCH} === name;
}
`;
}

/** Loads the patched menu parts of `host` in place of the file. Tells whether it did. */
export function faultPlugin(host: Host): { plugin: BunPlugin; loaded(): boolean } {
  let loaded = false;
  const filter = new RegExp(
    `[\\\\/]packages[\\\\/]${host}[\\\\/]src[\\\\/]menu[\\\\/]parts\\.tsx$`
  );
  return {
    loaded: () => loaded,
    plugin: {
      name: 'submenu-faults',
      setup(build) {
        build.onLoad({ filter }, ({ path }) => {
          loaded = true;
          return { contents: patchParts(host, readFileSync(path, 'utf8')), loader: 'tsx' };
        });
      },
    },
  };
}

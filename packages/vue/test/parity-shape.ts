// After pptx-editor/packages/vue/test/parity-shape.ts at d4502552 (EigenPal). Differences: the
// probes mount the XLSX Editor parts (the editor, its root, viewport, content, toolbar, the
// toolbar's slot, group, action, and separator parts, the formula bar, the sheet tabs, the zoom
// control, the status message, `LocaleProvider`, and the menu bar and its parts), and the value
// probes check the paired props that show in a part alone (`label` of the viewport, `hidden`,
// `preset`, and `t` of the toolbar, `t` of the status message, and the props of the slot and
// group parts that render without a bar). A menu of the bar renders in a bar whose state holds it
// open (`OpenBar`), so its panel slot renders. The
// probe helpers and the shape that `check:parity-contract` reads are the same.
//
// The Vue adapter's runtime shape for the parity check: each paired component's declared props
// and emits (the runtime truth; the public prop types derive from them), and mount probes that
// prove a host `class` and the `className` prop land on an element, every mapped slot renders,
// and that a paired prop given a value shows in the part. Static reads cannot prove these: a
// root that renders only its slot drops `class` with a Vue warning.
//
// Registers happy-dom, so it runs in its own process (`bun run check:parity-contract`) or in
// the DOM test run (`bun run test:dom`), never in the engine test run.

import { GlobalRegistrator } from '@happy-dom/global-registrator';

export interface VueComponentShape {
  readonly props: readonly string[];
  readonly emits: readonly string[];
  /** A host `class` on the component lands on a rendered element. */
  readonly classLands: boolean;
  /** A `className` prop value lands on a rendered element (false when there is no such prop). */
  readonly classNameLands: boolean;
  /** The slots whose content renders: `default` and each named slot the contract maps. */
  readonly slots: readonly string[];
  /** Value probes: a paired prop, given a value, shows in the rendered part (name → passed). */
  readonly values: Readonly<Record<string, boolean>>;
}

/** One value probe: mount the part with `props` and check that `shows` finds their effect. */
interface ValueProbe {
  readonly props: Record<string, unknown>;
  readonly shows: (scope: ParentNode) => boolean;
}

export type VueAdapterShape = Readonly<Record<string, VueComponentShape>>;

const PROBE_CLASS = 'xlsx-parity-probe';
const PROBE_CLASS_NAME = 'xlsx-parity-class-name';
const slotId = (slot: string): string => `xlsx-parity-slot-${slot}`;

/** The part of `scripts/parity/parity.contract.json` the probes read. */
interface ParityContract {
  readonly components: Record<
    string,
    { readonly reactRenderPropsAsVueSlots?: Record<string, string> } | string
  >;
}

interface ComponentDefinition {
  readonly props?: Record<string, unknown> | readonly string[];
  readonly emits?: Record<string, unknown> | readonly string[];
}

const keys = (value: ComponentDefinition['props']): string[] =>
  Array.isArray(value) ? [...value] : Object.keys(value ?? {});

/** The slots a probe fills: `default`, and every Vue slot the contract maps for the part. */
function probedSlots(contract: ParityContract | undefined, name: string): string[] {
  const rules = contract?.components[name];
  const mapped =
    typeof rules === 'object' ? Object.values(rules.reactRenderPropsAsVueSlots ?? {}) : [];
  return [...new Set(['default', ...mapped])];
}

/**
 * Mount the paired Vue components and read their shape. With the contract, each probe also
 * fills every named slot the contract maps for the part.
 */
export async function vueAdapterShape(contract?: ParityContract): Promise<VueAdapterShape> {
  if (!GlobalRegistrator.isRegistered) GlobalRegistrator.register();
  const { computed, createApp, defineComponent, h, nextTick, provide, shallowRef } =
    await import('vue');
  const vue = await import('../src/index.ts');
  const menuParts = await import('../src/menu/parts.tsx');

  type Wrap = (node: ReturnType<typeof h>) => ReturnType<typeof h>;
  const inRoot: Wrap = (node) => h(vue.XlsxEditorRoot, null, () => [node]);
  const inViewport: Wrap = (node) => inRoot(h(vue.XlsxEditorViewport, null, () => [node]));
  // A menu of the bar renders its panel only while open: a bar with the probe menu open.
  const PROBE_MENU = 'xlsx-parity-menu';
  const OpenBar = defineComponent({
    setup(_props, { slots }) {
      const order = computed(() => [PROBE_MENU]);
      provide(menuParts.menuBarKey, {
        openMenu: shallowRef<string | null>(PROBE_MENU),
        open: () => undefined,
        focusRequest: { current: null },
        activeMenu: computed(() => PROBE_MENU),
        setActiveMenu: () => undefined,
        order,
        rtl: shallowRef(false),
        apple: shallowRef(false),
        closeAll: () => undefined,
        triggerOf: () => null,
      });
      return () => slots.default?.();
    },
  });
  const inOpenBar: Wrap = (node) => inViewport(h(OpenBar, null, () => [node]));
  // The context menu renders its rows only while open: an editor whose `contextMenu` handler
  // gets a request at once, for the active cell.
  const OpenContextMenu = defineComponent({
    setup(_props, { slots }) {
      const real = vue.useXlsxEditor();
      const opened = computed(() => {
        const editor = real.value;
        if (!editor) return null;
        const on: typeof editor.on = (event, handler) => {
          if (event !== 'contextMenu') return editor.on(event, handler);
          (handler as Parameters<typeof editor.on<'contextMenu'>>[1])({
            x: 0,
            y: 0,
            trigger: 'keyboard',
            kind: 'cells',
            sheetIndex: 0,
            range: { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } },
          });
          return () => undefined;
        };
        return new Proxy(editor, {
          get: (target, key) => (key === 'on' ? on : (Reflect.get(target, key, target) as unknown)),
        });
      });
      provide(vue.xlsxEditorKey, opened);
      return () => slots.default?.();
    },
  });
  const inOpenContextMenu: Wrap = (node) => inViewport(h(OpenContextMenu, null, () => [node]));

  const probes: Record<
    string,
    {
      component: unknown;
      props?: Record<string, unknown>;
      /** Renders the probed vnode inside another part (a toolbar inside a root). */
      wrap?: Wrap;
      /** Paired props that must show in the rendered part, by the React prop name. */
      values?: Record<string, ValueProbe>;
      /** The slots that each value probe fills (a part that renders nothing when empty). */
      valueSlots?: readonly string[];
    }
  > = {
    XlsxEditor: { component: vue.XlsxEditor },
    // The root renders no element of its own: only its default slot.
    XlsxEditorRoot: { component: vue.XlsxEditorRoot },
    XlsxEditorViewport: {
      component: vue.XlsxEditorViewport,
      wrap: inRoot,
      values: {
        label: {
          props: { label: 'Probe workbook' },
          shows: (s) => s.querySelector('[role="region"][aria-label="Probe workbook"]') !== null,
        },
      },
    },
    XlsxEditorContent: { component: vue.XlsxEditorContent, wrap: inViewport },
    XlsxEditorToolbar: {
      component: vue.XlsxEditorToolbar,
      wrap: inViewport,
      values: {
        hidden: {
          props: { hidden: ['font.bold'] },
          shows: (s) =>
            s.querySelector('[data-slot="font.italic"]') !== null &&
            s.querySelector('[data-slot="font.bold"]') === null,
        },
        preset: {
          props: { preset: false },
          shows: (s) =>
            s.querySelector('[role="toolbar"]') !== null &&
            s.querySelector('[data-group]') === null,
        },
        t: {
          props: { t: (key: string) => (key === 'formattingBar.label' ? 'Probe bar' : undefined) },
          shows: (s) => s.querySelector('[role="toolbar"][aria-label="Probe bar"]') !== null,
        },
      },
    },
    // The formula bar, the sheet tabs, the selection totals, and the zoom control render nothing
    // before a workbook opens: their `t` is checked by the adapter tests (`locale.test.ts`,
    // `selection-totals.test.ts`).
    FormulaBar: { component: vue.FormulaBar, wrap: inViewport },
    SheetTabs: { component: vue.SheetTabs, wrap: inViewport },
    SelectionTotals: { component: vue.SelectionTotals, wrap: inViewport },
    ZoomControl: { component: vue.ZoomControl, wrap: inViewport },
    // A host icon needs no root: it reads only the icon set of core.
    Icon: { component: vue.Icon },
    SheetPreview: { component: vue.SheetPreview },
    StatusMessage: {
      component: vue.StatusMessage,
      wrap: inViewport,
      values: {
        t: {
          props: { t: (key: string) => (key === 'status.empty' ? 'Probe status' : undefined) },
          shows: (s) => (s.textContent ?? '').includes('Probe status'),
        },
      },
    },
    // The provider renders only its default slot; its strings are checked by `locale.test.ts`.
    LocaleProvider: { component: vue.LocaleProvider, wrap: inViewport },
    // A slot alone renders its built-in control, so the control needs the editor's context.
    XlsxEditorToolbarSlot: {
      component: vue.XlsxEditorToolbarSlot,
      props: { slotId: 'font.bold' },
      wrap: inViewport,
      values: {
        slotId: {
          props: { slotId: 'font.italic' },
          shows: (s) => s.querySelector('[data-slot="font.italic"]') !== null,
        },
        hidden: {
          props: { hidden: true },
          shows: (s) => s.querySelector('[data-slot="font.bold"]') === null,
        },
        icon: {
          props: { icon: h('b', { id: 'xlsx-parity-icon' }) },
          shows: (s) => s.querySelector('[data-slot="font.bold"] #xlsx-parity-icon') !== null,
        },
      },
    },
    XlsxEditorMenu: {
      component: vue.XlsxEditorMenu,
      wrap: inViewport,
      values: {
        preset: {
          props: { preset: false },
          shows: (s) =>
            s.querySelector('[role="menubar"]') !== null && s.querySelector('[data-menu]') === null,
        },
      },
    },
    XlsxEditorContextMenu: {
      component: vue.XlsxEditorContextMenu,
      wrap: inOpenContextMenu,
      values: {
        preset: {
          props: { preset: false },
          shows: (s) =>
            s.querySelector('.xlsx-context-menu [role="menu"]') !== null &&
            s.querySelector('.xlsx-context-menu [data-slot]') === null,
        },
        disabled: {
          props: { disabled: true },
          shows: (s) => s.querySelector('.xlsx-context-menu [role="menu"]') === null,
        },
      },
    },
    XlsxEditorMenuMenu: {
      component: vue.XlsxEditorMenuMenu,
      props: { id: PROBE_MENU, label: 'Probe' },
      wrap: inOpenBar,
      values: {
        label: {
          props: { label: 'Probe label' },
          shows: (s) => s.querySelector('[role="menu"][aria-label="Probe label"]') !== null,
        },
        hidden: {
          props: { hidden: true },
          shows: (s) => s.querySelector('[data-menu]') === null,
        },
      },
    },
    XlsxEditorMenuItem: {
      component: vue.XlsxEditorMenuItem,
      props: { slotId: 'font.bold' },
      wrap: inViewport,
      values: {
        slotId: {
          props: { slotId: 'font.italic' },
          shows: (s) => s.querySelector('[data-slot="font.italic"]') !== null,
        },
        hidden: {
          props: { hidden: true },
          shows: (s) => s.querySelector('[data-slot]') === null,
        },
      },
    },
    XlsxEditorMenuRow: {
      component: vue.XlsxEditorMenuRow,
      values: {
        disabled: {
          props: { label: 'Probe', disabled: true },
          shows: (s) => s.querySelector('[aria-disabled="true"]') !== null,
        },
      },
    },
    XlsxEditorMenuGroup: {
      component: vue.XlsxEditorMenuGroup,
      values: {
        label: {
          props: { label: 'Probe group' },
          shows: (s) => s.querySelector('[role="group"][aria-label="Probe group"]') !== null,
        },
      },
    },
    XlsxEditorMenuSeparator: { component: vue.XlsxEditorMenuSeparator },
    XlsxEditorMenuSubmenu: {
      component: vue.XlsxEditorMenuSubmenu,
      props: { label: 'Probe' },
      wrap: inViewport,
    },
    XlsxEditorMenuEntry: {
      component: vue.XlsxEditorMenuEntry,
      props: { entry: { kind: 'item', slot: 'font.bold' } },
      wrap: inViewport,
    },
    XlsxEditorToolbarGroup: {
      component: vue.XlsxEditorToolbarGroup,
      props: { id: 'probe' },
      wrap: inViewport,
      // A group with no content renders nothing, so each value probe gives it a child.
      valueSlots: ['default'],
      values: {
        id: {
          props: { id: 'probe-id' },
          shows: (s) => s.querySelector('[data-host-group="probe-id"]') !== null,
        },
        label: {
          props: { label: 'Probe group' },
          shows: (s) => s.querySelector('[role="group"][aria-label="Probe group"]') !== null,
        },
        labelKey: {
          props: { labelKey: 'formattingBar.groups.file' },
          shows: (s) => s.querySelector('[role="group"][aria-label="File"]') !== null,
        },
        hidden: {
          props: { hidden: true },
          shows: (s) => s.querySelector('[data-host-group]') === null,
        },
      },
    },
    ToolbarAction: {
      component: vue.ToolbarAction,
      props: { label: 'Probe action' },
      wrap: inViewport,
      values: {
        label: {
          props: { label: 'Probe label' },
          shows: (s) => s.querySelector('button[aria-label="Probe label"]') !== null,
        },
        icon: {
          props: { icon: h('b', { id: 'xlsx-parity-icon' }) },
          shows: (s) => s.querySelector('button #xlsx-parity-icon') !== null,
        },
        active: {
          props: { active: true },
          shows: (s) => s.querySelector('button[aria-pressed="true"][data-active]') !== null,
        },
        disabled: {
          props: { disabled: true },
          shows: (s) => s.querySelector('button[aria-disabled="true"]') !== null,
        },
        disabledReason: {
          props: { disabled: true, disabledReason: 'Probe reason' },
          shows: (s) => s.querySelector('button[title="Probe reason"]') !== null,
        },
      },
    },
    ToolbarSeparator: { component: vue.ToolbarSeparator, wrap: inViewport },
  };

  type Probe = (typeof probes)[string];
  /** Mount one probe with the given slots filled, and read what renders. */
  const mount = async (
    probe: Probe,
    filled: readonly string[],
    value?: ValueProbe
  ): Promise<{
    classLands: boolean;
    classNameLands: boolean;
    slots: string[];
    shows: boolean;
  }> => {
    const props = keys((probe.component as ComponentDefinition).props);
    const host = document.createElement('div');
    document.body.append(host);
    const warn = console.warn;
    // Vue warns about the dropped `class` this probe is looking for; the probe reports it.
    console.warn = () => undefined;
    const slotContent = (slot: string) => () => h('i', { id: slotId(slot) });
    const node = () =>
      h(
        probe.component as Parameters<typeof h>[0],
        {
          class: PROBE_CLASS,
          ...(props.includes('className') ? { className: PROBE_CLASS_NAME } : {}),
          ...probe.props,
          ...value?.props,
        },
        Object.fromEntries(filled.map((slot) => [slot, slotContent(slot)]))
      );
    const app = createApp({ render: () => (probe.wrap ? probe.wrap(node()) : node()) });
    try {
      app.mount(host);
      await nextTick();
      return {
        classLands: host.querySelector(`.${PROBE_CLASS}`) !== null,
        classNameLands: host.querySelector(`.${PROBE_CLASS_NAME}`) !== null,
        slots: filled.filter((slot) => host.querySelector(`#${slotId(slot)}`) !== null),
        shows: value ? value.shows(host) : false,
      };
    } finally {
      app.unmount();
      host.remove();
      console.warn = warn;
    }
  };

  const out: Record<string, VueComponentShape> = {};
  for (const [name, probe] of Object.entries(probes)) {
    const definition = probe.component as ComponentDefinition;
    const slotNames = probedSlots(contract, name);
    // Every slot filled first. A part can render its class only without host content, so a
    // missing class gets a mount of its own with no slot.
    const all = await mount(probe, slotNames);
    let { classLands, classNameLands } = all;
    if (!classLands || !classNameLands) {
      const bare = await mount(probe, []);
      classLands ||= bare.classLands;
      classNameLands ||= bare.classNameLands;
    }
    const slots = new Set(all.slots);
    for (const slot of slotNames)
      if (!slots.has(slot) && (await mount(probe, [slot])).slots.includes(slot)) slots.add(slot);
    const values: Record<string, boolean> = {};
    for (const [prop, value] of Object.entries(probe.values ?? {}))
      values[prop] = (await mount(probe, probe.valueSlots ?? [], value)).shows;
    out[name] = {
      props: keys(definition.props),
      emits: keys(definition.emits),
      classLands,
      classNameLands,
      slots: slotNames.filter((slot) => slots.has(slot)),
      values,
    };
  }
  return out;
}

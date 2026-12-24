// The help in the popup of an open formula (`formula-menu.ts`): what the active function does, an
// example, what to write in the argument at the caret, and the keys. `formula-help.ts` gives the
// words, and the popup gives the place.
//
// STABLE ROWS: the help of every row of the list takes its room from the start, in one grid cell,
// and only one description shows. Comparing functions with the pointer changes neither the
// keyboard choice nor its accessible description. It never changes x:f (CT_CellFormula,
// ECMA-376 Part 1, 18.3.1.40). See formula-menu-help.test.ts for the interaction.
//
// QUIET: while the user picks cells, only the note of the argument stays, with no key and no
// button, so the popup covers few cells and takes no press. The user can hide the help with F1 or
// with the button, and the same key shows it again. The popup keeps that choice for the life of the
// editor.
//
// All words reach the page as text only, never as HTML.

import type { GridRange } from '../contracts/index.ts';
import type { FormulaHelp } from './formula-help.ts';

/** The words of the keys and of the change that F1 makes. */
export interface FormulaHelpWords {
  readonly example: string;
  readonly choose: string;
  readonly insert: string;
  readonly close: string;
  readonly hide: string;
  readonly show: string;
  readonly hidden: string;
  readonly shown: string;
}

/** The help that the caller of the popup has. */
export interface FormulaMenuHelp {
  /** The help of a row of the list, or of the signature. The popup asks only when it shows it. */
  readonly of: (index: number) => FormulaHelp;
  /** Whether Tab keeps the row `index` as typed, so it inserts nothing. */
  readonly whole: (index: number) => boolean;
  /** Whether the last key or press picked cells. */
  readonly picking: boolean;
  readonly words: FormulaHelpWords;
  /** A proposed reference for the first argument. Taking it only changes the draft. */
  readonly nearby?: { readonly range: GridRange; readonly label: string; take(): void } | undefined;
}

/** A formula that can go on to the next line after each comma, not inside an argument. */
const breakable = (doc: Document, text: string): (string | HTMLElement)[] =>
  text.split(/(?<=,)/).flatMap((part, i) => (i > 0 ? [doc.createElement('wbr'), part] : [part]));

/** The part of the popup below the list or the signature. @internal */
export class FormulaHelpPane {
  /** The choice of the user. */
  hidden = false;
  readonly #id: string;
  #given: FormulaMenuHelp | null = null;
  #body: HTMLElement | null = null;
  #details: HTMLElement[] = [];
  #shown: HTMLElement | undefined;
  #foot: HTMLElement | null = null;
  #position: HTMLElement | null = null;
  #insert: HTMLElement | null = null;
  #toggle: HTMLElement | null = null;
  #nearby: HTMLElement | null = null;
  #key = '';

  constructor(id: string) {
    this.#id = id;
  }

  get given(): FormulaMenuHelp | null {
    return this.#given;
  }

  /** Whether the help of a signature takes more than the line of the signature. */
  get tall(): boolean {
    return !!this.#given && !this.hidden && !this.#given.picking;
  }

  /** The details share one grid cell, so its size accounts for every choice. */
  get examplesFit(): boolean {
    const body = this.#body;
    return (
      !!body &&
      body.clientHeight > 0 &&
      body.scrollHeight <= body.clientHeight &&
      body.scrollWidth <= body.clientWidth
    );
  }

  /**
   * Show the help of `rows` rows before `end`, or with `rows` null the help of the signature.
   * Returns the note of the argument, or no text. The elements stay while the words are the same.
   */
  show(end: HTMLElement, given: FormulaMenuHelp | undefined, rows: number | null): string {
    this.#given = given ?? null;
    if (!given) {
      this.clear();
      return '';
    }
    const { words, picking } = given;
    const help = this.hidden ? [] : Array.from({ length: rows ?? 1 }, (_, i) => given.of(i));
    const nearby = !this.hidden && !picking && rows === null ? given.nearby?.label : undefined;
    const key = JSON.stringify([rows === null, picking, this.hidden, words, help, nearby]);
    if (key !== this.#key || this.#foot?.nextSibling !== end) {
      this.clear();
      this.#given = given;
      this.#key = key;
      this.#build(end, words, help, rows !== null, picking, nearby);
    }
    return [help[0]?.note, nearby && help[0]?.use, nearby].filter(Boolean).join(' ');
  }

  #build(
    end: HTMLElement,
    words: FormulaHelpWords,
    help: readonly FormulaHelp[],
    list: boolean,
    picking: boolean,
    nearby?: string
  ): void {
    const doc = end.ownerDocument;
    const make = (tag: string, name: string, text = ''): HTMLElement => {
      const node = doc.createElement(tag);
      node.className = `xlsx-formula-help${name}`;
      node.textContent = text;
      return node;
    };
    const body = make('div', '');
    this.#details = help.map(({ about, example, use, note }, i) => {
      const detail = make('div', '-detail');
      // A suggested argument names real cells (ECMA-376 Part 1, 18.17.2.3 and 18.17.2.4).
      // Keep the count with the address. Only a commit writes x:f (CT_CellFormula, 18.3.1.40).
      if (nearby && use) detail.setAttribute('data-range', '');
      detail.id = `${this.#id}-help-${i}`;
      if (note) detail.append(make('div', '-note', note));
      if (picking && !list) return detail;
      detail.append(make('div', '-about', about));
      if (!example) return detail;
      // A fixed example has no link to a cell in this workbook. A suggested argument
      // uses real references (ECMA-376 Part 1, 18.17.2.4). Neither writes x:f
      // (CT_CellFormula, 18.3.1.40). See __tests__/formula-nearby.test.ts.
      const line = make('div', '-example', nearby ? '' : words.example + ' ');
      const code = make('code', '-formula');
      // Formula text reads from left to right in every chrome.
      code.dir = 'ltr';
      const [before, active, after] = example;
      code.append(...breakable(doc, before));
      if (active) code.append(make('strong', '-argument', active), ...breakable(doc, after));
      line.append(code);
      if (use) line.append(' ', make('span', '-use', use));
      detail.append(line);
      return detail;
    });
    body.append(...this.#details);
    // The status tells the note, and the active row names its detail.
    if (!list) body.setAttribute('aria-hidden', 'true');
    body.hidden = !this.#details.some((detail) => detail.hasChildNodes());
    const foot = make('div', '-keys');
    if (list) {
      this.#position = make('span', '-position');
      this.#position.dir = 'ltr';
      // Each option already tells a screen reader its position and list size.
      this.#position.setAttribute('aria-hidden', 'true');
      foot.append(this.#position);
    }
    if (list && !this.hidden) {
      this.#insert = make('span', '-key', words.insert);
      foot.append(
        make('span', '-key', words.choose),
        this.#insert,
        make('span', '-key', words.close)
      );
    }
    if (nearby) {
      const insert = make('button', '-range', nearby);
      insert.setAttribute('type', 'button');
      insert.tabIndex = -1;
      insert.setAttribute('aria-keyshortcuts', 'Tab');
      if (help[0]?.use) insert.setAttribute('aria-label', nearby + ' · ' + help[0].use);
      this.#nearby = insert;
      foot.append(insert);
    }
    const toggle = make('button', '-toggle', this.hidden ? words.show : words.hide);
    toggle.setAttribute('type', 'button');
    // The keyboard stays in the text area, where F1 does the same.
    toggle.tabIndex = -1;
    toggle.setAttribute('aria-keyshortcuts', 'F1');
    foot.append(toggle);
    foot.hidden = picking && !list;
    this.#body = body;
    this.#foot = foot;
    this.#toggle = toggle;
    end.before(body, foot);
    if (!list) this.describe(0);
  }

  /** Show another example in the same space. Leave the list and the keyboard hints alone. */
  describe(index: number): void {
    // Use the first spelling suggestion until the user chooses one.
    const next = this.#details[Math.max(0, index)];
    if (next === this.#shown) return;
    this.#shown?.removeAttribute('data-active');
    next?.toggleAttribute('data-active', true);
    this.#shown = next;
  }

  /** Show the help of the active row `index`, which `row` then names as its description. */
  activate(rows: readonly HTMLElement[], index: number): void {
    this.describe(index);
    const insert = !!this.#given && index >= 0 && !this.#given.whole(index);
    rows.forEach((row, i) => {
      row.toggleAttribute('data-insert', insert && i === index);
      const detail = this.#details[i];
      if (detail && i === index) row.setAttribute('aria-describedby', detail.id);
      else row.removeAttribute('aria-describedby');
    });
    if (this.#position) {
      const text = rows.length > 1 ? `${index < 0 ? '–' : index + 1} / ${rows.length}` : '';
      if (this.#position.textContent !== text) this.#position.textContent = text;
      this.#position.hidden = text === '';
    }
    // The room of the key stays, so the next keys do not move.
    this.#insert?.toggleAttribute('data-off', !insert);
  }

  /** The signature can stand alone until the user requests the help or the window grows. */
  showToggle(brief: boolean): void {
    if (!this.#toggle || !this.#given) return;
    const { words } = this.#given;
    const label = brief || this.hidden ? words.show : words.hide;
    if (this.#toggle.textContent !== label) this.#toggle.textContent = label;
  }

  /** Whether an event is on the button that hides and shows the help. */
  toggles(event: Event): boolean {
    return !!this.#toggle && event.composedPath().includes(this.#toggle);
  }

  /** A click must hit the current button. Tab must see its full label. */
  range(event?: Event): HTMLElement | null {
    const button = this.#nearby;
    return button && (!event || event.composedPath().includes(button)) ? button : null;
  }

  clear(): void {
    this.#nearby = null;
    this.#body?.remove();
    this.#foot?.remove();
    this.#body = this.#foot = this.#insert = this.#toggle = this.#position = null;
    this.#details = [];
    this.#shown = undefined;
    this.#given = null;
    this.#key = '';
  }
}

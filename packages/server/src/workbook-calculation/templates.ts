/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// One connected index build owns these templates. The source supplies the translated text
// of each shared child. See x:f (CT_CellFormula, ST_Formula, ST_CellFormulaType),
// ECMA-376 Part 1, 18.3.1.40, 18.18.35 and 18.18.6. A template shares syntax only.
// The graph resolves sheets, names and dependencies separately for each formula cell.
import {
  MAX_COLS,
  MAX_ROWS,
  tokenizeFormula,
  type FormulaToken,
  type RefAxis,
  type RefEnd,
} from '@xlsx-editor.dev/core/store';
import { parseFormula, type FormulaNode, type FormulaTree } from '../formula/parser';

const MAX_ENTRIES = 512;
const MAX_BYTES = 4 * 1024 * 1024;

interface Template {
  readonly tree: FormulaTree;
  /** Token index of each node. A call or an operator can follow its operands in the tree. */
  readonly positions: Uint16Array;
  readonly bytes: number;
}

// ECMA-376 Part 1, 18.17.2.3.1 and 18.17.2.3.2. Only relative axes use offsets.
// A string identifies an absolute axis. A missing axis selects a whole row or column.
function axis(value: RefAxis | undefined, origin: number): number | string | null {
  if (!value) return null;
  return value.absolute ? `$${value.index}` : value.index - origin;
}

// Calls with references in x:f (CT_CellFormula, ECMA-376 Part 1,
// 18.3.1.40 and 18.17.2.1) can differ only in their integer arguments.
// These unsigned decimal digits always give an exact finite number. The
// parser keeps the sign separately. An array stores its numbers inside
// one node, so keep every literal of a formula with an array in the key.
const integer = (token: FormulaToken) =>
  token.kind === 'number' && /^[0-9]{1,15}$/.test(token.text);

/** Fixed fields per token kind. Quoted text and sheet prefixes cannot introduce fields. */
function keyOf(tokens: readonly FormulaToken[], row: number, col: number): string {
  const fields: (string | number | null)[] = [];
  const varying =
    tokens.some((t) => t.kind === 'function') &&
    tokens.some((t) => t.kind === 'reference') &&
    !tokens.some((t) => t.kind === 'arrayOpen');
  for (const token of tokens) {
    fields.push(token.kind);
    if (token.kind === 'reference') {
      fields.push(
        token.shape,
        token.sheet?.raw ?? '',
        axis(token.from.row, row),
        axis(token.from.col, col),
        axis(token.to?.row, row),
        axis(token.to?.col, col)
      );
    } else fields.push(varying && integer(token) ? null : token.text);
  }
  return JSON.stringify(fields);
}

function positionsOf(tree: FormulaTree, tokens: readonly FormulaToken[]): Uint16Array {
  const byStart = new Map<number, number>();
  tokens.forEach((token, i) => byStart.set(token.start, i));
  // The core tokenizer admits at most 4,096 tokens. Only actual nodes occupy slots.
  return Uint16Array.from(tree.nodes, (node) => byStart.get(node.start)!);
}

/** The key already matched the shape and the absolute markers. */
function sameEnd(a?: RefEnd, b?: RefEnd): boolean {
  return a?.row?.index === b?.row?.index && a?.col?.index === b?.col?.index;
}

/** Use the current tokens for both bounds and offsets. For example, Z9 can become AA10. */
function bind({ tree, positions }: Template, tokens: readonly FormulaToken[]): FormulaTree {
  let nodes: FormulaNode[] | undefined;
  for (let i = 0; i < tree.nodes.length; i += 1) {
    const node = tree.nodes[i]!;
    const token = tokens[positions[i]!]!;
    if (
      node.kind === 'reference' &&
      token.kind === 'reference' &&
      (!sameEnd(node.from, token.from) || !sameEnd(node.to, token.to))
    ) {
      nodes ??= tree.nodes.slice();
      nodes[i] = {
        ...node,
        start: token.start,
        from: token.from,
        ...(token.to ? { to: token.to } : {}),
      };
    } else if (node.kind === 'number' && integer(token) && node.value !== Number(token.text)) {
      nodes ??= tree.nodes.slice();
      nodes[i] = { kind: 'number', value: Number(token.text), start: token.start };
    } else if (node.start !== token.start) {
      nodes ??= tree.nodes.slice();
      nodes[i] = { ...node, start: token.start };
    }
  }
  return nodes ? { nodes, root: tree.root } : tree;
}

export class FormulaTemplates {
  readonly #entries = new Map<string, Template>();
  readonly #maxBytes: number;
  readonly #work = {
    codeUnits: 0,
    tokens: 0,
    keyCodeUnits: 0,
    parses: 0,
    grammarTokens: 0,
    parseTokens: 0,
    indexedTokens: 0,
    hits: 0,
    bindings: 0,
    refusals: 0,
    evictions: 0,
    bypasses: 0,
    retainedBytes: 0,
    peakBytes: 0,
  };

  /** Trusted callers can lower the retention limit. Zero disables retention. */
  constructor(maxBytes = MAX_BYTES) {
    this.#maxBytes =
      Number.isSafeInteger(maxBytes) && maxBytes >= 0 ? Math.min(MAX_BYTES, maxBytes) : MAX_BYTES;
  }

  /** Count supplied code units, tokens returned by core, and nodes visited on hits. */
  work() {
    return Object.freeze({ ...this.#work, entries: this.#entries.size });
  }

  /** The caller charges the build budget for the text before this read, including hits. */
  read(text: string, row: number, col: number): FormulaTree | null {
    const work = this.#work;
    // ECMA-376 Part 1, 18.17.5.1. The source uses zero-based coordinates.
    if (
      !Number.isInteger(row) ||
      row < 0 ||
      row >= MAX_ROWS ||
      !Number.isInteger(col) ||
      col < 0 ||
      col >= MAX_COLS
    ) {
      work.refusals += 1;
      return null;
    }
    work.codeUnits += text.length;
    const read = tokenizeFormula(text);
    if (!read.ok) {
      work.refusals += 1;
      return null;
    }
    const { tokens } = read;
    work.tokens += tokens.length;
    const key = keyOf(tokens, row, col);
    work.keyCodeUnits += key.length;
    const known = this.#entries.get(key);
    if (known) {
      work.hits += 1;
      work.bindings += known.tree.nodes.length;
      return bind(known, tokens);
    }
    work.parses += 1;
    const parsed = parseFormula(tokens);
    work.grammarTokens += parsed.work.grammarTokens;
    work.parseTokens += parsed.work.parseTokens;
    if (!parsed.ok) {
      work.refusals += 1;
      return null;
    }
    // Reserve the entry, key, text copies, nodes, reference endpoints and position slots.
    // These are retention estimates. The tokenizer bounds all temporary work per formula.
    const bytes = 512 + 2 * key.length + 8 * text.length + 512 * tokens.length;
    if (bytes > this.#maxBytes) {
      work.bypasses += 1;
      return parsed.tree;
    }
    while (this.#entries.size >= MAX_ENTRIES || work.retainedBytes + bytes > this.#maxBytes) {
      const [oldest, entry] = this.#entries.entries().next().value!;
      this.#entries.delete(oldest);
      work.retainedBytes -= entry.bytes;
      work.evictions += 1;
    }
    work.retainedBytes += bytes;
    work.peakBytes = Math.max(work.peakBytes, work.retainedBytes);
    work.indexedTokens += tokens.length;
    const positions = positionsOf(parsed.tree, tokens);
    this.#entries.set(key, { tree: parsed.tree, positions, bytes });
    return parsed.tree;
  }
}

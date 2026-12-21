// The text index of the shared string table: for each plain text, the position of its first
// item. Immutable, so an append costs the new items and not the table (change
// `workbook-action-performance`, task 2.2).
//
// The shared string table is `x:sst` (`CT_Sst`, ECMA-376 Part 1, 18.4.9), a sequence of `x:si`
// items (`CT_Rst`, 18.4.8). A cell of `t="s"` names an item by its position. The store only
// appends items and never removes or reorders one (design D2 of `typed-ooxml-workbook-editor`).
//
// The index is a hash trie: a branch holds up to 32 slots, chosen by 5 bits of the hash of a text
// at each level. An append copies only the branches on the path to each new text and shares the
// rest with the revision that it starts from. No revision changes after it is made, so an
// earlier revision never sees a later text, and two appends to one revision (a refused
// transaction, a test run of an edit, or two stores that open one package) do not interfere. A
// revision reaches only its own entries and the branches that it shares: when a revision is
// dropped, the branches and entries that only it reached are released with it. A revision holds
// no tree node, no part, and no earlier revision.
//
// The branches that one append makes are changed in place while that append runs, and never
// after: each append has its own owner number, and only a branch of that owner is changed. So an
// append of k texts copies at most 7 branches of at most 32 slots for each text (a 32-bit hash
// in 5-bit steps). Texts with one hash share a bucket, a `Map` that an append copies: a set of
// texts made to share one hash costs a copy of their bucket, never more than one copy of the
// texts that the bucket holds.

// Defined as `true` in the package build, so each work probe below is dead code there
// (`work-probe.ts`).
declare const __XLSX_SHIPPING__: true | undefined;

/** A text and the position of its first item. */
interface Leaf {
  readonly t: 0;
  readonly key: string;
  readonly hash: number;
  readonly value: number;
}

/** The texts of one hash. */
interface Bucket {
  readonly t: 1;
  readonly hash: number;
  readonly map: Map<string, number>;
  readonly owner: number;
}

/** Up to 32 slots, one for each set bit of `bitmap`, in bit order. */
interface Branch {
  readonly t: 2;
  bitmap: number;
  readonly slots: Slot[];
  readonly owner: number;
}

type Slot = Leaf | Bucket | Branch;

/** The work of one append: the owner of the branches that it makes, and what it copies. */
interface Session {
  readonly owner: number;
  nodes: number;
  slots: number;
}

// The owner number of the next append. Not document state: it only tells appends apart.
let owners = 0;

// Work counters for tests, as `sheetIndexTestRecorder` (`workbook/sheet-index.ts`): a count is
// exact on every machine. A shipped build removes each increment.
let appended = 0;
let nodesMade = 0;
let slotsCopied = 0;

/**
 * @internal The texts that appends wrote to a text index; the branches and buckets that they
 * made or copied; and the slots and bucket entries that those copies hold. The storage that an
 * append adds beyond the revision it starts from is at most these, plus one entry per text. Not
 * on any entry.
 */
export function textIndexTestRecorder(): {
  readonly appended: number;
  readonly nodes: number;
  readonly slots: number;
  reset(): void;
} {
  return {
    get appended() {
      return appended;
    },
    get nodes() {
      return nodesMade;
    },
    get slots() {
      return slotsCopied;
    },
    reset() {
      appended = 0;
      nodesMade = 0;
      slotsCopied = 0;
    },
  };
}

/** FNV-1a over the UTF-16 code units: deterministic, and only a choice of slot. */
function hashOf(text: string): number {
  let h = 0x811c9dc5;
  for (let i = 0; i < text.length; i += 1) h = Math.imul(h ^ text.charCodeAt(i), 0x01000193);
  return h >>> 0;
}

function popcount(x: number): number {
  x -= (x >>> 1) & 0x55555555;
  x = (x & 0x33333333) + ((x >>> 2) & 0x33333333);
  x = (x + (x >>> 4)) & 0x0f0f0f0f;
  return Math.imul(x, 0x01010101) >>> 24;
}

function lookup(root: Slot | undefined, key: string, hash: number): number | undefined {
  let node = root;
  let shift = 0;
  while (node) {
    if (node.t === 2) {
      const bit = 1 << ((hash >>> shift) & 31);
      if ((node.bitmap & bit) === 0) return undefined;
      node = node.slots[popcount(node.bitmap & (bit - 1))];
      shift += 5;
    } else if (node.t === 0) return node.hash === hash && node.key === key ? node.value : undefined;
    else return node.hash === hash ? node.map.get(key) : undefined;
  }
  return undefined;
}

/** `node` itself when this append made it, else a copy that this append owns. */
function ownBranch(node: Branch, s: Session): Branch {
  if (node.owner === s.owner) return node;
  if (typeof __XLSX_SHIPPING__ === 'undefined') {
    s.nodes += 1;
    s.slots += node.slots.length;
  }
  return { t: 2, bitmap: node.bitmap, slots: node.slots.slice(), owner: s.owner };
}

/** A branch that separates two slots of different hashes, from level `shift` down. */
function split(a: Leaf | Bucket, b: Leaf, shift: number, s: Session): Branch {
  const ia = (a.hash >>> shift) & 31;
  const ib = (b.hash >>> shift) & 31;
  if (typeof __XLSX_SHIPPING__ === 'undefined') s.nodes += 1;
  if (ia === ib)
    return { t: 2, bitmap: 1 << ia, slots: [split(a, b, shift + 5, s)], owner: s.owner };
  return {
    t: 2,
    bitmap: (1 << ia) | (1 << ib),
    slots: ia < ib ? [a, b] : [b, a],
    owner: s.owner,
  };
}

/** `node` with `leaf` added. The text of `leaf` is not in `node`. */
function insert(node: Slot | undefined, leaf: Leaf, shift: number, s: Session): Slot {
  if (!node) return leaf;
  if (node.t === 2) {
    const bit = 1 << ((leaf.hash >>> shift) & 31);
    const at = popcount(node.bitmap & (bit - 1));
    const b = ownBranch(node, s);
    if (b.bitmap & bit) b.slots[at] = insert(b.slots[at], leaf, shift + 5, s);
    else {
      b.slots.splice(at, 0, leaf);
      b.bitmap |= bit;
    }
    return b;
  }
  if (node.hash !== leaf.hash) return split(node, leaf, shift, s);
  if (node.t === 1) {
    let bucket = node;
    if (bucket.owner !== s.owner) {
      if (typeof __XLSX_SHIPPING__ === 'undefined') {
        s.nodes += 1;
        s.slots += bucket.map.size;
      }
      bucket = { t: 1, hash: bucket.hash, map: new Map(bucket.map), owner: s.owner };
    }
    bucket.map.set(leaf.key, leaf.value);
    return bucket;
  }
  if (typeof __XLSX_SHIPPING__ === 'undefined') s.nodes += 1;
  const map = new Map([
    [node.key, node.value],
    [leaf.key, leaf.value],
  ]);
  return { t: 1, hash: node.hash, map, owner: s.owner };
}

// The accessor of `textIndexSizeForTest`, set by the class below outside a shipped build.
let rootOf: ((rev: TextIndexRevision) => Slot | undefined) | undefined;

/** The text index as one revision of the shared string table sees it. Immutable. */
export class TextIndexRevision {
  readonly #root: Slot | undefined;
  /** The number of `x:si` items of the revision. */
  readonly count: number;

  private constructor(root: Slot | undefined, count: number) {
    this.#root = root;
    this.count = count;
  }

  /** The revision of an empty table. */
  static empty(): TextIndexRevision {
    return new TextIndexRevision(undefined, 0);
  }

  /** The first position whose item is the plain text `text`, or undefined. */
  find(text: string): number | undefined {
    return lookup(this.#root, text, hashOf(text));
  }

  /**
   * The revision with one more item for each entry of `texts`, at positions `count` onward. An
   * entry is the plain text of its item, or undefined for an item that is not plain text. A
   * text that the index holds keeps its first position. This revision does not change.
   */
  append(texts: readonly (string | undefined)[]): TextIndexRevision {
    owners += 1;
    const s: Session = { owner: owners, nodes: 0, slots: 0 };
    let root = this.#root;
    let at = this.count;
    let written = 0;
    for (const text of texts) {
      if (text !== undefined) {
        const hash = hashOf(text);
        if (lookup(root, text, hash) === undefined) {
          root = insert(root, { t: 0, key: text, hash, value: at }, 0, s);
          if (typeof __XLSX_SHIPPING__ === 'undefined') written += 1;
        }
      }
      at += 1;
    }
    if (typeof __XLSX_SHIPPING__ === 'undefined') {
      appended += written;
      nodesMade += s.nodes;
      slotsCopied += s.slots;
    }
    return new TextIndexRevision(root, at);
  }

  static {
    // The accessor of `textIndexSizeForTest`. A shipped build removes it.
    if (typeof __XLSX_SHIPPING__ === 'undefined') rootOf = (rev) => rev.#root;
  }
}

/**
 * @internal What the index of `rev` reaches: each text, the branches and buckets, and the item
 * count of the revision. For the retention tests. Not on any entry, and absent from a shipped
 * build.
 */
export function textIndexSizeForTest(rev: TextIndexRevision): {
  readonly index: { readonly texts: readonly string[] };
  readonly positions: number;
  readonly texts: number;
  readonly nodes: number;
} {
  const texts: string[] = [];
  let nodes = 0;
  const walk = (node: Slot | undefined): void => {
    if (!node) return;
    if (node.t === 0) texts.push(node.key);
    else if (node.t === 1) {
      nodes += 1;
      for (const key of node.map.keys()) texts.push(key);
    } else {
      nodes += 1;
      for (const slot of node.slots) walk(slot);
    }
  };
  walk(rootOf!(rev));
  return { index: { texts }, positions: rev.count, texts: texts.length, nodes };
}

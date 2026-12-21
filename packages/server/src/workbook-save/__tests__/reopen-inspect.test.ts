/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The independent package reader of the reopen checks (server task 2.5). It shares no code with
// the writer or the core reader: its own zip reader with CRC and size limits, its own bounded XML
// parser with namespace resolution and no document type declaration, and checks of content types
// (ECMA-376 Part 2), internal relationships, the child order of `x:workbook` (18.2.27) and of
// `x:worksheet` (18.3.1.99), cells (`x:c`, 18.3.1.4; `x:v`, 18.3.1.96; `ST_CellType`, 18.18.11),
// shared formulas (`x:f`, 18.3.1.40; `ST_CellFormulaType`, 18.18.6), the shared string table
// (`x:sst`, 18.4.9), the calculation chain (`x:calcChain`, 18.6.2), and the calculation flags
// (`x:calcPr`, `CT_CalcPr`, 18.2.2; `x:sheetCalcPr`, `CT_SheetCalcPr`, 18.3.1.79).
// It also lists the relationships of each source (ECMA-376 Part 2, 6.5), the media type of each
// part (Part 2, 7.2.3), and each part that no relationship chain from the package reaches: a
// reader that follows relationships never finds such a part, so its content is lost.
// `reopen-corpus.test.ts` uses it on each saved copy of the corpus. `writePackage` makes changed
// copies for the regression tests of `reopen-tamper.test.ts`.
import { describe, expect, test } from 'bun:test';
import { inflateRawSync } from 'node:zlib';
import { buildXlsx, c, NS_X, row } from '../../../../../scripts/fixtures/builder.ts';

// ---------------------------------------------------------------- independent package reader

/** Bounds of the independent reader. Every corpus file is far smaller. */
const MAX_ENTRIES = 256;
const MAX_ENTRY_BYTES = 4 * 1024 * 1024;
const MAX_TOTAL_BYTES = 16 * 1024 * 1024;
const MAX_XML_NODES = 100_000;
const MAX_XML_DEPTH = 64;

const CRC_TABLE = (() => {
  const t = new Uint32Array(256);
  for (let n = 0; n < 256; n++) {
    let x = n;
    for (let k = 0; k < 8; k++) x = x & 1 ? 0xedb88320 ^ (x >>> 1) : x >>> 1;
    t[n] = x >>> 0;
  }
  return t;
})();

export function crc32(bytes: Uint8Array): number {
  let x = 0xffffffff;
  for (const b of bytes) x = CRC_TABLE[(x ^ b) & 0xff]! ^ (x >>> 8);
  return (x ^ 0xffffffff) >>> 0;
}

/** The parts of a zip package by part name (`/xl/workbook.xml`). Throws a fixed message. */
export function readPackage(bytes: Uint8Array): Map<string, Uint8Array> {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const u16 = (at: number) => view.getUint16(at, true);
  const u32 = (at: number) => view.getUint32(at, true);
  let eocd = -1;
  for (let at = bytes.byteLength - 22; at >= Math.max(0, bytes.byteLength - 65_557); at--) {
    if (u32(at) === 0x06054b50) {
      eocd = at;
      break;
    }
  }
  if (eocd < 0) throw new Error('zip: no end record');
  const count = u16(eocd + 10);
  const cdOffset = u32(eocd + 16);
  if (count === 0xffff || cdOffset === 0xffffffff) throw new Error('zip: zip64');
  if (count > MAX_ENTRIES) throw new Error('zip: too many entries');
  const parts = new Map<string, Uint8Array>();
  const seen = new Set<string>();
  let total = 0;
  for (let i = 0, at = cdOffset; i < count; i++) {
    if (u32(at) !== 0x02014b50) throw new Error('zip: bad central record');
    const method = u16(at + 10);
    const crc = u32(at + 16);
    const csize = u32(at + 20);
    const usize = u32(at + 24);
    const nameLen = u16(at + 28);
    const extraLen = u16(at + 30);
    const commentLen = u16(at + 32);
    const local = u32(at + 42);
    const name = new TextDecoder('utf-8', { fatal: true }).decode(
      bytes.subarray(at + 46, at + 46 + nameLen)
    );
    at += 46 + nameLen + extraLen + commentLen;
    if (name.startsWith('/') || name.includes('\\') || name.split('/').includes('..'))
      throw new Error('zip: unsafe name');
    if (seen.has(name.toLowerCase())) throw new Error('zip: duplicate name');
    seen.add(name.toLowerCase());
    if (usize > MAX_ENTRY_BYTES || (total += usize) > MAX_TOTAL_BYTES)
      throw new Error('zip: too large');
    if (u32(local) !== 0x04034b50) throw new Error('zip: bad local record');
    const start = local + 30 + u16(local + 26) + u16(local + 28);
    const data = bytes.subarray(start, start + csize);
    if (data.byteLength !== csize) throw new Error('zip: truncated');
    let out: Uint8Array;
    if (method === 0) out = data.slice();
    else if (method === 8)
      out = new Uint8Array(inflateRawSync(data, { maxOutputLength: Math.max(1, usize) }));
    else throw new Error('zip: unknown method');
    if (out.byteLength !== usize) throw new Error('zip: size mismatch');
    if (crc32(out) !== crc) throw new Error('zip: crc mismatch');
    parts.set(`/${name}`, out);
  }
  return parts;
}

export interface XmlNode {
  /** The namespace URI, or '' for none. */
  readonly ns: string;
  readonly local: string;
  readonly attrs: ReadonlyMap<string, string>;
  readonly children: XmlNode[];
  /** Character data directly inside this element, joined. */
  text: string;
}

const ENTITIES: Record<string, string> = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };

function decodeText(raw: string): string {
  return raw.replace(/&([^;&<]*);|&/g, (m, name: string | undefined) => {
    if (name === undefined) throw new Error('xml: bare ampersand');
    if (name in ENTITIES) return ENTITIES[name]!;
    const code = name.startsWith('#x')
      ? Number.parseInt(name.slice(2), 16)
      : name.startsWith('#')
        ? Number.parseInt(name.slice(1), 10)
        : Number.NaN;
    if (!Number.isInteger(code) || code < 1 || code > 0x10ffff) throw new Error('xml: bad entity');
    return String.fromCodePoint(code);
  });
}

/** A bounded XML parser: well-formedness, namespaces, no document type declaration. */
export function parseXml(source: string): XmlNode {
  const text = source.charCodeAt(0) === 0xfeff ? source.slice(1) : source;
  const stack: { node: XmlNode; names: string; scope: Map<string, string> }[] = [];
  let root: XmlNode | null = null;
  let nodes = 0;
  let at = 0;
  const attrRe = /\s+([A-Za-z_][\w.:-]*)\s*=\s*("([^"<]*)"|'([^'<]*)')/y;
  while (at < text.length) {
    const lt = text.indexOf('<', at);
    const chunk = text.slice(at, lt < 0 ? text.length : lt);
    if (chunk.length > 0) {
      if (stack.length === 0) {
        if (chunk.trim() !== '') throw new Error('xml: text outside the root');
      } else stack[stack.length - 1]!.node.text += decodeText(chunk);
    }
    if (lt < 0) break;
    at = lt;
    if (text.startsWith('<?', at)) {
      const end = text.indexOf('?>', at);
      if (end < 0) throw new Error('xml: open instruction');
      at = end + 2;
    } else if (text.startsWith('<!--', at)) {
      const end = text.indexOf('-->', at);
      if (end < 0) throw new Error('xml: open comment');
      at = end + 3;
    } else if (text.startsWith('<![CDATA[', at)) {
      const end = text.indexOf(']]>', at);
      if (end < 0 || stack.length === 0) throw new Error('xml: bad character data');
      stack[stack.length - 1]!.node.text += text.slice(at + 9, end);
      at = end + 3;
    } else if (text.startsWith('<!', at)) {
      throw new Error('xml: declaration');
    } else if (text.startsWith('</', at)) {
      const end = text.indexOf('>', at);
      const name = text.slice(at + 2, end).trim();
      const top = stack.pop();
      if (end < 0 || top === undefined || top.names !== name) throw new Error('xml: bad end tag');
      at = end + 1;
    } else {
      const m = /<([A-Za-z_][\w.:-]*)/y;
      m.lastIndex = at;
      const open = m.exec(text);
      if (open === null) throw new Error('xml: bad tag');
      const qname = open[1]!;
      at = m.lastIndex;
      const raw = new Map<string, string>();
      for (;;) {
        attrRe.lastIndex = at;
        const a = attrRe.exec(text);
        if (a === null) break;
        if (raw.has(a[1]!)) throw new Error('xml: duplicate attribute');
        raw.set(a[1]!, decodeText(a[3] ?? a[4] ?? ''));
        at = attrRe.lastIndex;
      }
      const rest = /\s*(\/?)>/y;
      rest.lastIndex = at;
      const close = rest.exec(text);
      if (close === null) throw new Error('xml: bad tag end');
      at = rest.lastIndex;
      const parentScope = stack[stack.length - 1]?.scope ?? new Map<string, string>();
      const scope = new Map(parentScope);
      for (const [k, v] of raw) {
        if (k === 'xmlns') scope.set('', v);
        else if (k.startsWith('xmlns:')) scope.set(k.slice(6), v);
      }
      const colon = qname.indexOf(':');
      const prefix = colon < 0 ? '' : qname.slice(0, colon);
      const ns = scope.get(prefix);
      if (prefix !== '' && ns === undefined) throw new Error('xml: unbound prefix');
      const node: XmlNode = {
        ns: ns ?? '',
        local: colon < 0 ? qname : qname.slice(colon + 1),
        attrs: raw,
        children: [],
        text: '',
      };
      if (++nodes > MAX_XML_NODES || stack.length >= MAX_XML_DEPTH)
        throw new Error('xml: too large');
      if (stack.length === 0) {
        if (root !== null) throw new Error('xml: second root');
        root = node;
      } else stack[stack.length - 1]!.node.children.push(node);
      if (close[1] !== '/') stack.push({ node, names: qname, scope });
    }
  }
  if (root === null || stack.length !== 0) throw new Error('xml: unclosed');
  return root;
}

const kids = (n: XmlNode, local: string, ns = NS_X) =>
  n.children.filter((k) => k.local === local && k.ns === ns);
const kid = (n: XmlNode, local: string, ns = NS_X) => kids(n, local, ns)[0];

const NS_PKG_REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const NS_CT = 'http://schemas.openxmlformats.org/package/2006/content-types';
const NS_DOC_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const REL = `${NS_DOC_REL}/`;

/** `CT_Worksheet` children in schema order (ECMA-376 Part 1, 18.3.1.99; the Transitional schema). */
const WORKSHEET_ORDER = [
  'sheetPr', 'dimension', 'sheetViews', 'sheetFormatPr', 'cols', 'sheetData', 'sheetCalcPr',
  'sheetProtection', 'protectedRanges', 'scenarios', 'autoFilter', 'sortState',
  'dataConsolidate', 'customSheetViews', 'mergeCells', 'phoneticPr', 'conditionalFormatting',
  'dataValidations', 'hyperlinks', 'printOptions', 'pageMargins', 'pageSetup', 'headerFooter',
  'rowBreaks', 'colBreaks', 'customProperties', 'cellWatches', 'ignoredErrors', 'smartTags',
  'drawing', 'legacyDrawing', 'legacyDrawingHF', 'drawingHF', 'picture', 'oleObjects',
  'controls', 'webPublishItems', 'tableParts', 'extLst',
]; // prettier-ignore
/** `CT_Workbook` children in schema order (ECMA-376 Part 1, 18.2.27). */
const WORKBOOK_ORDER = [
  'fileVersion', 'fileSharing', 'workbookPr', 'workbookProtection', 'bookViews', 'sheets',
  'functionGroups', 'externalReferences', 'definedNames', 'calcPr', 'oleSize',
  'customWorkbookViews', 'pivotCaches', 'smartTagPr', 'smartTagTypes', 'webPublishing',
  'fileRecoveryPr', 'webPublishObjects', 'extLst',
]; // prettier-ignore
/** The error values that a cell can hold. */
const ERRORS = new Set([
  '#NULL!',
  '#DIV/0!',
  '#VALUE!',
  '#REF!',
  '#NAME?',
  '#NUM!',
  '#N/A',
  '#GETTING_DATA',
]);
/** Elements that `CT_Worksheet` and `CT_Workbook` allow at most once. */
// ECMA-376 Part 1, 18.3.1.4, CT_Cell. A cell permits one x:f (CT_CellFormula,
// 18.3.1.40) and one x:v (ST_Xstring, 18.3.1.96) before any x:is or x:extLst.
const CELL_ORDER = ['f', 'v', 'is', 'extLst'];
const ONCE = new Set(['calcPr', 'sheetCalcPr', 'sheetData', 'sheets', ...CELL_ORDER]);

/** True when the main-namespace children of `n` follow `order` and repeat only where allowed. */
function inOrder(n: XmlNode, order: readonly string[]): boolean {
  let last = -1;
  const seen = new Set<string>();
  for (const k of n.children) {
    if (k.ns !== NS_X) continue;
    const i = order.indexOf(k.local);
    if (i < 0 || i < last) return false;
    if (ONCE.has(k.local) && seen.has(k.local)) return false;
    seen.add(k.local);
    last = i;
  }
  return true;
}

export interface CellXml {
  readonly t: string | null;
  readonly v: string | null;
  /** Stored formula text, or null for a cell without a formula. A shared child can omit its text. */
  readonly f: string | null;
  readonly ft: string | null;
  readonly ref: string | null;
  readonly si: string | null;
  /** The text a reader shows: the shared string item, the inline string, or the `str` cache. */
  readonly text: string | null;
}

/** One relationship (Part 2, 6.5.3.4), with its target resolved to a part name. */
export interface Relationship {
  readonly id: string;
  readonly type: string;
  readonly target: string;
  readonly external: boolean;
}

export interface Inspection {
  readonly parts: ReadonlyMap<string, Uint8Array>;
  /** The parsed XML parts, by part name. */
  readonly trees: ReadonlyMap<string, XmlNode>;
  /** The media type of each part, from the Media Types stream (Part 2, 7.2.3). */
  readonly contentTypes: ReadonlyMap<string, string>;
  /** The relationships by source part name; `/` is the package. */
  readonly relationships: ReadonlyMap<string, readonly Relationship[]>;
  /** The worksheet part of each sheet name. */
  readonly sheetParts: ReadonlyMap<string, string>;
  /** By `Sheet!A1`. */
  readonly cells: ReadonlyMap<string, CellXml>;
  readonly sheets: readonly string[];
  /** `x:calcPr` attributes. */
  readonly calcPr: ReadonlyMap<string, string>;
  /** `x:sheetCalcPr` attributes by sheet name; absent sheets have none. */
  readonly sheetCalcPr: ReadonlyMap<string, ReadonlyMap<string, string>>;
  readonly strings: readonly string[];
  /** `x:sst/@count` as written, and the shared string references of the worksheets. */
  readonly sstCount: { readonly written: number | null; readonly references: number };
  /** Every rule that the package breaks; empty for a sound package. */
  readonly problems: readonly string[];
}

export const decode = (b: Uint8Array) => new TextDecoder('utf-8', { fatal: true }).decode(b);

/** Column letters and row number of `A1`, as zero-based numbers. */
function address(ref: string): [number, number] {
  const m = /^([A-Z]{1,3})([1-9]\d*)$/.exec(ref);
  if (m === null) throw new Error(`bad address ${ref}`);
  let col = 0;
  for (const ch of m[1]!) col = col * 26 + (ch.charCodeAt(0) - 64);
  return [Number(m[2]) - 1, col - 1];
}

/** A range: 0-based, inclusive. */
interface Range {
  readonly top: number;
  readonly left: number;
  readonly bottom: number;
  readonly right: number;
}

/** One end of an A1 reference (ECMA-376 Part 1, 18.17.2.3.1): `$`, letters of any case, a row. */
const A1_END = /^(?:\$?([A-Za-z]{1,3}))?(?:\$?([0-9]+))?$/;

/**
 * The range of an `@ref` (`ST_Ref`, 18.18.62) in the A1 style (18.17.2.3.1): one cell, two cells,
 * whole columns or whole rows, with ends in either order. Undefined when it names no range.
 */
export function refRange(ref: string): Range | undefined {
  const ends = ref.split(':');
  if (ends.length > 2) return undefined;
  const read = (end: string) => {
    const m = A1_END.exec(end);
    if (m === null || (m[1] === undefined && m[2] === undefined)) return undefined;
    let col: number | undefined;
    if (m[1] !== undefined) {
      col = 0;
      for (const ch of m[1].toUpperCase()) col = col * 26 + (ch.charCodeAt(0) - 64);
      if (col > 16384) return undefined;
      col -= 1;
    }
    const row = m[2] === undefined ? undefined : Number(m[2]) - 1;
    if (row !== undefined && !(row >= 0 && row < 1048576)) return undefined;
    return { row, col };
  };
  const a = read(ends[0]!);
  const b = read(ends[1] ?? ends[0]!);
  if (a === undefined || b === undefined) return undefined;
  const kind = (e: { row?: number; col?: number }) =>
    e.row !== undefined && e.col !== undefined ? 'cell' : e.col !== undefined ? 'col' : 'row';
  if (kind(a) !== kind(b) || (kind(a) !== 'cell' && ends.length !== 2)) return undefined;
  const span = (x: number | undefined, y: number | undefined, last: number) =>
    x === undefined || y === undefined ? [0, last] : [Math.min(x, y), Math.max(x, y)];
  const [top, bottom] = span(a.row, b.row, 1048575);
  const [left, right] = span(a.col, b.col, 16383);
  return { top: top!, left: left!, bottom: bottom!, right: right! };
}

function inRange(range: Range, ref: string): boolean {
  const [r, col] = address(ref);
  return r >= range.top && r <= range.bottom && col >= range.left && col <= range.right;
}

const meet = (a: Range, b: Range) =>
  a.top <= b.bottom && b.top <= a.bottom && a.left <= b.right && b.left <= a.right;

/** The most master ranges of one sheet that the reader compares pair by pair. */
const MAX_MASTERS = 2048;

/** The target part of a relationship of `source`, resolved as OPC part names are. */
function resolve(source: string, target: string): string {
  if (target.startsWith('/')) return target;
  const base = source.slice(0, source.lastIndexOf('/') + 1);
  const out: string[] = [];
  for (const seg of `${base}${target}`.split('/')) {
    if (seg === '..') out.pop();
    else if (seg !== '.' && seg !== '') out.push(seg);
  }
  return `/${out.join('/')}`;
}

/** The source part of a relationships part: `/xl/_rels/workbook.xml.rels` gives `/xl/workbook.xml`. */
// `/_rels/.rels` gives `/`, the package.
function relsSource(name: string): string {
  const m = /^(.*)\/_rels\/([^/]*)\.rels$/.exec(name);
  return m === null ? '' : `${m[1]}/${m[2]}`;
}

/** Reads `bytes` independently of the writer and the core reader, and lists every problem. */
export function inspect(bytes: Uint8Array): Inspection {
  const problems: string[] = [];
  const parts = readPackage(bytes);
  const xml = new Map<string, XmlNode>();
  for (const [name, data] of parts) {
    if (!/\.(xml|rels)$/.test(name)) continue;
    try {
      xml.set(name, parseXml(decode(data)));
    } catch (e) {
      problems.push(`${name}: ${(e as Error).message}`);
    }
  }
  // Content types: each part has one; each override names a part.
  const types = xml.get('/[Content_Types].xml');
  const defaults = new Map<string, string>();
  const overrides = new Map<string, string>();
  if (types === undefined || types.ns !== NS_CT) problems.push('content types: missing');
  else {
    for (const d of kids(types, 'Default', NS_CT))
      defaults.set(
        (d.attrs.get('Extension') ?? '').toLowerCase(),
        d.attrs.get('ContentType') ?? ''
      );
    for (const o of kids(types, 'Override', NS_CT))
      overrides.set(
        (o.attrs.get('PartName') ?? '').toLowerCase(),
        o.attrs.get('ContentType') ?? ''
      );
    for (const name of overrides.keys())
      if (![...parts.keys()].some((p) => p.toLowerCase() === name))
        problems.push(`content types: override of a missing part ${name}`);
  }
  const typeOf = (name: string) =>
    overrides.get(name.toLowerCase()) ??
    defaults.get(name.slice(name.lastIndexOf('.') + 1).toLowerCase());
  const contentTypes = new Map<string, string>();
  for (const name of parts.keys()) {
    if (name === '/[Content_Types].xml') continue;
    const type = typeOf(name);
    if (type) contentTypes.set(name, type);
    else problems.push(`no content type: ${name}`);
  }
  // ECMA-376 Part 2, 6.5.3.4, CT_Relationship. Id is xsd:ID (an NCName after
  // whitespace collapse). XML 1.0, 2.3 defines the name characters. Exclude colons.
  const start =
    'A-Z_a-z\u00C0-\u00D6\u00D8-\u00F6\u00F8-\u02FF\u0370-\u037D\u037F-\u1FFF\u200C-\u200D\u2070-\u218F' +
    '\u2C00-\u2FEF\u3001-\uD7FF\uF900-\uFDCF\uFDF0-\uFFFD\u{10000}-\u{EFFFF}';
  const idPattern = new RegExp(
    '^[' + start + '][' + start + '0-9.·\u0300-\u036F\u203F-\u2040-]*$',
    'u'
  );
  // Relationships: internal only, unique ids, every target present.
  const relsOf = new Map<string, Map<string, Relationship>>();
  for (const [name, node] of xml) {
    if (!name.endsWith('.rels')) continue;
    if (node.ns !== NS_PKG_REL) problems.push(`${name}: not relationships`);
    const source = relsSource(name);
    if (source !== '/' && !parts.has(source))
      problems.push(`${name}: relationships of a missing part ${source}`);
    const byId = new Map<string, Relationship>();
    for (const r of kids(node, 'Relationship', NS_PKG_REL)) {
      const id = (r.attrs.get('Id') ?? '').replace(/[\t\r\n ]+/g, ' ').replace(/^ | $/g, '');
      if (!idPattern.test(id)) problems.push(`${name}: invalid id ${id}`);
      if (byId.has(id)) problems.push(`${name}: duplicate id ${id}`);
      const mode = r.attrs.get('TargetMode') ?? 'Internal';
      if (mode !== 'Internal' && mode !== 'External')
        problems.push(`${name}: invalid target mode ${mode}`);
      const external = mode === 'External';
      if (external) problems.push(`${name}: external ${id}`);
      const target = resolve(source, r.attrs.get('Target') ?? '');
      if (!parts.has(target)) problems.push(`${name}: missing target ${target}`);
      byId.set(id, { id, type: r.attrs.get('Type') ?? '', target, external });
    }
    relsOf.set(source, byId);
  }
  // Reachability: follow internal relationships from the package. A part outside every chain is
  // invisible to a reader that follows relationships.
  const reached = new Set<string>(['/']);
  const queue = ['/'];
  for (let next = queue.shift(); next !== undefined; next = queue.shift())
    for (const r of relsOf.get(next)?.values() ?? [])
      if (!r.external && parts.has(r.target) && !reached.has(r.target)) {
        reached.add(r.target);
        queue.push(r.target);
      }
  for (const name of parts.keys())
    if (name !== '/[Content_Types].xml' && !name.endsWith('.rels') && !reached.has(name))
      problems.push(`unreachable part ${name}`);
  const workbook = xml.get('/xl/workbook.xml');
  if (workbook === undefined || workbook.local !== 'workbook' || workbook.ns !== NS_X)
    throw new Error(`no workbook: ${problems.join('; ')}`);
  if (!inOrder(workbook, WORKBOOK_ORDER)) problems.push('workbook: child order or count');
  const wbRels = relsOf.get('/xl/workbook.xml') ?? new Map<string, Relationship>();
  const calcPr = new Map(kid(workbook, 'calcPr')?.attrs ?? []);
  // Shared strings: the text of an `x:si` or an `x:is` is its `x:t` and the `x:t` of its runs.
  const textOf = (si: XmlNode): string =>
    (kid(si, 't')?.text ?? '') +
    kids(si, 'r')
      .map((r) => kid(r, 't')?.text ?? '')
      .join('');
  let strings: string[] = [];
  let sstCount: string | undefined;
  let sstUnique: string | undefined;
  const sstRel = [...wbRels.values()].find((r) => r.type === `${REL}sharedStrings`);
  if (sstRel !== undefined) {
    const sst = xml.get(sstRel.target);
    if (sst === undefined || sst.local !== 'sst') problems.push('shared strings: unreadable');
    else {
      strings = kids(sst, 'si').map(textOf);
      sstCount = sst.attrs.get('count');
      sstUnique = sst.attrs.get('uniqueCount');
    }
  }
  // Worksheets, cells and shared formulas.
  const cells = new Map<string, CellXml>();
  const sheetCalcPr = new Map<string, ReadonlyMap<string, string>>();
  const sheetNames: string[] = [];
  const sheetById = new Map<string, string>();
  const sheetParts = new Map<string, string>();
  let sharedRefs = 0;
  for (const s of kids(kid(workbook, 'sheets') ?? workbook, 'sheet')) {
    const name = s.attrs.get('name') ?? '';
    // x:sheet (CT_Sheet, ECMA-376 Part 1, 18.2.19). A second occurrence must
    // not replace the first sheet's cells or calculation flags in this inspection.
    const id = s.attrs.get('sheetId') ?? '';
    if (!name || sheetParts.has(name) || !id || sheetById.has(id))
      problems.push(`invalid or duplicate sheet ${name} (${id})`);
    sheetNames.push(name);
    sheetById.set(id, name);
    const rel = wbRels.get(s.attrs.get('r:id') ?? '');
    if (rel !== undefined) sheetParts.set(name, rel.target);
    const ws = rel && xml.get(rel.target);
    if (ws === undefined || ws.local !== 'worksheet' || ws.ns !== NS_X) {
      problems.push(`sheet ${name}: unreadable`);
      continue;
    }
    if (!inOrder(ws, WORKSHEET_ORDER)) problems.push(`sheet ${name}: child order or count`);
    const scp = kid(ws, 'sheetCalcPr');
    if (scp !== undefined) sheetCalcPr.set(name, new Map(scp.attrs));
    const masters = new Map<number, { ref: string; at: string; range: Range | undefined }>();
    const ranges: { ref: string; range: Range }[] = [];
    const children: { si: number; at: string }[] = [];
    let lastRow = 0;
    for (const r of kids(kid(ws, 'sheetData') ?? ws, 'row')) {
      const rn = Number(r.attrs.get('r'));
      if (!(rn > lastRow)) problems.push(`sheet ${name}: row order`);
      lastRow = rn;
      let lastCol = -1;
      for (const cell of kids(r, 'c')) {
        const ref = cell.attrs.get('r') ?? '';
        const [cr, cc] = address(ref);
        if (cr !== rn - 1 || cc <= lastCol) problems.push(`sheet ${name}: cell order ${ref}`);
        lastCol = cc;
        if (!inOrder(cell, CELL_ORDER)) problems.push(`${name}!${ref}: child order or count`);
        const f = kid(cell, 'f');
        const t = cell.attrs.get('t') ?? null;
        const v = kid(cell, 'v')?.text ?? null;
        const inline = kid(cell, 'is');
        const x: CellXml = {
          t,
          v,
          f: f === undefined ? null : f.text,
          ft: f?.attrs.get('t') ?? null,
          ref: f?.attrs.get('ref') ?? null,
          si: f?.attrs.get('si') ?? null,
          text:
            t === 's'
              ? (strings[Number(v)] ?? null)
              : t === 'inlineStr' && inline !== undefined
                ? textOf(inline)
                : t === 'str'
                  ? v
                  : null,
        };
        cells.set(`${name}!${ref}`, x);
        if (x.t === 's') {
          sharedRefs += 1;
          const i = Number(x.v);
          if (!Number.isInteger(i) || i < 0 || i >= strings.length)
            problems.push(`${name}!${ref}: shared string index`);
        }
        if (x.t === 'e' && !ERRORS.has(x.v ?? '')) problems.push(`${name}!${ref}: error text`);
        if (x.t === 'b' && x.v !== '0' && x.v !== '1') problems.push(`${name}!${ref}: boolean`);
        // Only a formula with both attributes shares its text (x:f, CT_CellFormula,
        // ECMA-376 Part 1, 18.3.1.40). Compare the xsd:unsignedInt values independently.
        if (x.ft === 'shared') {
          if (x.si === null) {
            if (!x.f) problems.push(`${name}!${ref}: missing formula and group`);
            continue;
          }
          const si = Number(x.si);
          if (!/^[ \t\n\r]*[+-]?[0-9]+[ \t\n\r]*$/.test(x.si) || si < 0 || si > 4294967295)
            problems.push(`${name}!${ref}: invalid group`);
          else if (x.ref !== null) {
            if (masters.has(si)) problems.push(`${name}: two masters of ${si}`);
            if (!x.f) problems.push(`${name}!${ref}: master without text`);
            const range = refRange(x.ref);
            if (range === undefined) problems.push(`${name}!${ref}: invalid range ${x.ref}`);
            else {
              if (!inRange(range, ref)) problems.push(`${name}!${ref}: master outside ${x.ref}`);
              ranges.push({ ref: x.ref, range });
            }
            masters.set(si, { ref: x.ref, at: ref, range });
          } else children.push({ si, at: ref });
        }
      }
    }
    for (const ch of children) {
      const m = masters.get(ch.si);
      if (m === undefined) problems.push(`${name}!${ch.at}: no master of ${ch.si}`);
      else if (m.range !== undefined && !inRange(m.range, ch.at))
        problems.push(`${name}!${ch.at}: outside ${m.ref}`);
    }
    // Master ranges of one sheet shall not overlap (18.3.1.40).
    if (ranges.length > MAX_MASTERS) problems.push(`sheet ${name}: too many masters to compare`);
    else
      for (let i = 0; i < ranges.length; i += 1)
        for (let j = i + 1; j < ranges.length; j += 1)
          if (meet(ranges[i]!.range, ranges[j]!.range))
            problems.push(
              `sheet ${name}: master ranges ${ranges[i]!.ref} and ${ranges[j]!.ref} overlap`
            );
  }
  if (sstUnique !== undefined && Number(sstUnique) !== strings.length)
    problems.push(`shared strings: uniqueCount ${sstUnique} for ${strings.length} items`);
  // The calculation chain names formula cells only (ECMA-376 Part 1, 18.6.1 and 18.6.2).
  const chainRel = [...wbRels.values()].find((r) => r.type === `${REL}calcChain`);
  const chain = chainRel && xml.get(chainRel.target);
  if (chain !== undefined) {
    let sheet = '';
    for (const e of kids(chain, 'c')) {
      const i = e.attrs.get('i');
      if (i !== undefined) sheet = sheetById.get(i) ?? '';
      const cell = cells.get(`${sheet}!${e.attrs.get('r') ?? ''}`);
      if (cell === undefined || cell.f === null)
        problems.push(`chain: ${sheet}!${e.attrs.get('r')} is not a formula cell`);
    }
  }
  return {
    parts,
    trees: xml,
    contentTypes,
    relationships: new Map([...relsOf].map(([k, v]) => [k, [...v.values()]])),
    sheetParts,
    cells,
    sheets: sheetNames,
    calcPr,
    sheetCalcPr,
    strings,
    sstCount: { written: sstCount === undefined ? null : Number(sstCount), references: sharedRefs },
    problems,
  };
}

/** Each relationship as `source type target`, sorted: ids are left out. */
export function relationshipFacts(i: Inspection): string[] {
  const out: string[] = [];
  for (const [source, list] of i.relationships)
    for (const r of list)
      out.push(`${source} ${r.type} ${r.target}${r.external ? ' external' : ''}`);
  return out.sort();
}

/** A zip package with stored entries, for changed copies in tests. Part names start with `/`. */
export function writePackage(parts: ReadonlyMap<string, Uint8Array>): Uint8Array {
  const enc = new TextEncoder();
  const local: Uint8Array[] = [];
  const central: Uint8Array[] = [];
  let offset = 0;
  for (const [part, data] of parts) {
    const name = enc.encode(part.slice(1));
    const crc = crc32(data);
    const head = new DataView(new ArrayBuffer(30));
    head.setUint32(0, 0x04034b50, true);
    head.setUint16(4, 20, true);
    head.setUint32(14, crc, true);
    head.setUint32(18, data.byteLength, true);
    head.setUint32(22, data.byteLength, true);
    head.setUint16(26, name.byteLength, true);
    local.push(new Uint8Array(head.buffer), name, data);
    const dir = new DataView(new ArrayBuffer(46));
    dir.setUint32(0, 0x02014b50, true);
    dir.setUint16(4, 20, true);
    dir.setUint16(6, 20, true);
    dir.setUint32(16, crc, true);
    dir.setUint32(20, data.byteLength, true);
    dir.setUint32(24, data.byteLength, true);
    dir.setUint16(28, name.byteLength, true);
    dir.setUint32(42, offset, true);
    central.push(new Uint8Array(dir.buffer), name);
    offset += 30 + name.byteLength + data.byteLength;
  }
  const size = central.reduce((n, b) => n + b.byteLength, 0);
  const end = new DataView(new ArrayBuffer(22));
  end.setUint32(0, 0x06054b50, true);
  end.setUint16(8, parts.size, true);
  end.setUint16(10, parts.size, true);
  end.setUint32(12, size, true);
  end.setUint32(16, offset, true);
  return Buffer.concat([...local, ...central, new Uint8Array(end.buffer)]);
}

/** A boolean attribute with its schema default. */
function flag(attrs: ReadonlyMap<string, string> | undefined, name: string, dflt: boolean) {
  const v = attrs?.get(name);
  if (v === undefined) return dflt;
  if (v === '1' || v === 'true') return true;
  if (v === '0' || v === 'false') return false;
  throw new Error(`bad boolean ${name}=${v}`);
}

/** The flags of `x:calcPr` (18.2.2) with the schema defaults. */
export function calcFlags(i: Inspection) {
  return {
    fullCalcOnLoad: flag(i.calcPr, 'fullCalcOnLoad', false),
    calcCompleted: flag(i.calcPr, 'calcCompleted', true),
    calcOnSave: flag(i.calcPr, 'calcOnSave', true),
  };
}

/** The `fullCalcOnLoad` of each worksheet's `x:sheetCalcPr` (18.3.1.79), default false. */
export function sheetFlags(i: Inspection): Record<string, boolean> {
  return Object.fromEntries(
    i.sheets.map((s) => [s, flag(i.sheetCalcPr.get(s), 'fullCalcOnLoad', false)])
  );
}

describe('the independent reader rejects what it must', () => {
  test('bad XML: a document type, an unbound prefix, a bad entity and a mismatched end tag', () => {
    for (const bad of [
      '<!DOCTYPE x><x/>',
      '<a:x/>',
      '<x>&nope;</x>',
      '<x>a & b</x>',
      '<x><y></x></y>',
      '<x/><y/>',
      '<x a="1" a="2"/>',
    ])
      expect(() => parseXml(bad)).toThrow();
    expect(parseXml('<x xmlns="u"><y a="&amp;&#65;">t&lt;</y></x>').children[0]).toMatchObject({
      ns: 'u',
      local: 'y',
      text: 't<',
    });
  });

  test('a damaged package: a changed byte fails the CRC check, a cut end has no end record', () => {
    const bytes = buildXlsx({ sheets: [{ name: 'S', rows: row(1, [c('A1', 1)]) }] });
    expect(readPackage(bytes).has('/xl/workbook.xml')).toBe(true);
    const cut = bytes.subarray(0, bytes.byteLength - 30);
    expect(() => readPackage(cut)).toThrow();
    // Flip one byte inside the first stored or compressed entry data.
    const damaged = bytes.slice();
    const nameLen = damaged[26]! | (damaged[27]! << 8);
    damaged[30 + nameLen + 2]! ^= 0xff;
    expect(() => readPackage(damaged)).toThrow();
  });

  test('an invalid group, duplicate masters and a missing formula each fail inspection', () => {
    const rows = row(1, [
      '<c r="A1"><f t="shared" si="07" ref="A1">1</f></c>',
      '<c r="B1"><f t="shared" si=" +7 " ref="B1">2</f></c>',
      '<c r="C1"><f t="shared" si="-7"/></c>',
      '<c r="D1"><f t="shared"/></c>',
    ]);
    const result = inspect(buildXlsx({ sheets: [{ name: 'S', rows }] }));
    expect(result.problems).toEqual([
      'S: two masters of 7',
      'S!C1: invalid group',
      'S!D1: missing formula and group',
    ]);
  });

  test('a broken package reports each problem', () => {
    const broken = buildXlsx({
      strings: ['x'],
      sheets: [
        {
          name: 'S',
          rows:
            row(1, ['<c r="A1" t="s"><v>5</v></c>']) +
            row(2, ['<c r="A2"><f t="shared" si="7"/><v>1</v></c>']),
          calcPr: 'fullCalcOnLoad="1"',
          afterMerges: '<sheetCalcPr fullCalcOnLoad="1"/>',
        },
      ],
      extraParts: [['xl/x.xml', '', new TextEncoder().encode('<x/>'), 'urn:test:x']],
    });
    const p = inspect(broken).problems.join('\n');
    expect(p).toContain('S!A1: shared string index');
    expect(p).toContain('S!A2: no master of 7');
    expect(p).toContain('sheet S: child order or count');
  });

  test('a part that no relationship reaches, and relationships of a missing part', () => {
    const bytes = buildXlsx({
      sheets: [{ name: 'S', rows: row(1, [c('A1', 1)]) }],
      extraParts: [['xl/x.xml', 'application/xml', new TextEncoder().encode('<x/>'), 'urn:test:x']],
    });
    const parts = readPackage(bytes);
    expect(inspect(writePackage(parts)).problems).toEqual([]);
    const rels = '/xl/_rels/workbook.xml.rels';
    const text = decode(parts.get(rels)!);
    const check = (attr: string) => {
      const altered = text.replace(/<Relationship [^>]*urn:test:x[^>]*\/>/, (r) =>
        r.replace(/Id="[^"]*"/, attr)
      );
      expect(altered).not.toBe(text);
      const changed = new Map(parts).set(rels, new TextEncoder().encode(altered));
      return inspect(writePackage(changed)).problems;
    };
    for (const attr of ['', 'Id=""', 'Id="123"', 'Id="A:B"', 'Id="a b"'])
      expect(check(attr).join('\n')).toContain('invalid id');
    expect(check('Id="entry" TargetMode="InValid"').join('\n')).toContain('invalid target mode');
    expect(check('Id="résultat" TargetMode="Internal"')).toEqual([]);
    const cut = text.replace(/<Relationship [^>]*urn:test:x[^>]*\/>/, '');
    expect(cut).not.toBe(text);
    const dropped = new Map(parts).set(rels, new TextEncoder().encode(cut));
    expect(inspect(writePackage(dropped)).problems).toEqual(['unreachable part /xl/x.xml']);
    const orphan = new Map(parts).set('/xl/_rels/gone.xml.rels', parts.get(rels)!);
    expect(inspect(writePackage(orphan)).problems).toEqual([
      '/xl/_rels/gone.xml.rels: relationships of a missing part /xl/gone.xml',
    ]);
  });
});

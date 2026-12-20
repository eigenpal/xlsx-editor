// The stored preview of a diagram (change `workbook-diagrams`, task 1.3; design "Load, edit and
// save", steps 1 to 3). Core does not lay out a diagram: it previews the drawing that the file
// stores as its fallback, or it identifies the diagram as one without a preview. The reader
// counts the points and connections of the data model for a description, within limits, and
// never walks the graph that the connections make, so a cyclic model costs the same as any
// other.
//
// - The Diagram Data part (ECMA-376 Part 1, 14.2.4) holds `dgm:dataModel` (`CT_DataModel`,
//   21.4.2.10): `dgm:ptLst` (`CT_PtList`, 21.4.3.6) with `dgm:pt` (`CT_Pt`, 21.4.3.5), and an
//   optional `dgm:cxnLst` (`CT_CxnList`, 21.4.3.3) with `dgm:cxn` (`CT_Cxn`, 21.4.3.2). A
//   `dgm:pt` with no `@type` is a `node` (`ST_PtType`); the reader counts an `asst` (assistant)
//   as a node too. A `dgm:cxn` with no `@type` is a `parOf` (`ST_CxnType`). The text of a node
//   is its `dgm:t` text body (`a:CT_TextBody`, 21.4.3.8), as `text-body.ts` reads it.
//   `dgm:ptLst` is required and occurs once: a data model with none, or with two, is refused as
//   malformed, never read as an empty diagram. The reader loops over the children of each list
//   directly and stops at the first item past `maxDiagramItems`, which it counts as read.
// - The layout, style, and colors parts hold `dgm:layoutDef` (21.4.2.16), `dgm:styleDef`
//   (21.4.5.7), and `dgm:colorsDef` (21.4.4.3). The reader checks the root of each, within the
//   limits of the cache: `missing` names a relationship that does not resolve, and `unreadable` a
//   part that resolves but that the cache refuses or whose root is another element.
// - The fallback drawing is not part of ECMA-376: `dgm:extLst` (`a:CT_OfficeArtExtensionList`)
//   of the data model holds an extension whose `@relId` names a relationship of the drawing part
//   that holds the frame (`PREVIEW_REL.diagramDrawing`). The reader checks that the part exists
//   and that its root is the drawing of that extension. It never reads the extension otherwise.
//   Two extensions that name different relationships are ambiguous: the fallback is refused.

import type { Element, XmlPart } from '../package/tree.ts';
import { attr } from '../package/query.ts';
import { textBodyText } from './text-body.ts';
import {
  isRefusal,
  refused,
  type DrawingPreviewCache,
  type DrawingPreviewLimits,
  type PreviewRefusal,
} from './preview-cache.ts';
import {
  PREVIEW_NS,
  PREVIEW_REL,
  relatedPart,
  type FrameTarget,
  type RelatedPart,
} from './frame-target.ts';

export interface DiagramPreview {
  readonly kind: 'diagram';
  /** Stored content is never current on open. */
  readonly freshness: 'stored';
  readonly dataPart: string;
  /**
   * The stored fallback drawing that a preview shows, or the reason that there is none:
   * `absent` when the data model names no fallback, or the refusal of the part that it names.
   */
  readonly fallback: { readonly partName: string } | PreviewRefusal | 'absent';
  /** Nodes (`node` and `asst` points) and `parOf` connections, up to the limit. */
  readonly nodes: number;
  readonly connections: number;
  /** The text of the first nodes, in document order, for a description. */
  readonly texts: readonly string[];
  /** The layout, style, and colors parts whose relationship does not resolve. */
  readonly missing: readonly Companion[];
  /** The layout, style, and colors parts that resolve, but are refused or have another root. */
  readonly unreadable: readonly Companion[];
  /** A limit stopped the count, or cut a node text. */
  readonly truncated: boolean;
}

type Companion = 'layout' | 'style' | 'colors';

/** The root element of each companion part. */
const COMPANION_ROOT: Readonly<Record<Companion, string>> = {
  layout: 'layoutDef',
  style: 'styleDef',
  colors: 'colorsDef',
};

/** The node texts that a preview keeps for a description. */
const MAX_TEXTS = 32;
/** The most extensions (`a:ext`) of a data model that the reader examines for its fallback. */
const MAX_EXTENSIONS = 64;

interface ModelRead {
  readonly nodes: number;
  readonly connections: number;
  readonly texts: readonly string[];
  readonly truncated: boolean;
  /** The `@relId` of the fallback drawing extension, when there is one. */
  readonly fallbackId?: string;
  /** Two fallback extensions name different relationships, or there are too many to read. */
  readonly fallbackAmbiguous: boolean;
}

const isDgm = (el: Element, local: string) => el.ns === PREVIEW_NS.diagram && el.local === local;

/** The text of a node: its `dgm:t` text body as `text-body.ts` reads it, cut at `max`. */
function nodeText(pt: Element, max: number): { text: string; cut: boolean } {
  for (const c of pt.children)
    if (c.type === 'element' && isDgm(c, 't')) return textBodyText(c, max);
  return { text: '', cut: false };
}

function readModel(xml: XmlPart, limits: DrawingPreviewLimits): ModelRead | PreviewRefusal {
  const root = xml.root;
  if (!isDgm(root, 'dataModel')) return refused('wrong-root', xml.partName);
  let items = 0;
  let truncated = false;
  let nodes = 0;
  let connections = 0;
  const texts: string[] = [];
  let fallbackId: string | undefined;
  let fallbackAmbiguous = false;
  let ptLists = 0;
  /** Read one item of a list, or false when it is past the item limit. */
  const item = (el: Element): boolean => {
    if (items >= limits.maxDiagramItems) return false;
    items += 1;
    const type = attr(el, 'type')?.trim();
    if (isDgm(el, 'pt') && (type === undefined || type === 'node' || type === 'asst')) {
      nodes += 1;
      if (texts.length < MAX_TEXTS) {
        const read = nodeText(el, limits.maxText);
        texts.push(read.text);
        // A cut text is not the whole node text: the description is not complete.
        if (read.cut) truncated = true;
      }
    } else if (isDgm(el, 'cxn') && (type === undefined || type === 'parOf')) connections += 1;
    return true;
  };
  /** Read the fallback extensions of an `a:ext`, at most `MAX_EXTENSIONS` in all. */
  let extensions = 0;
  const extension = (ext: Element) => {
    for (const inner of ext.children) {
      if (inner.type !== 'element') continue;
      if (inner.ns !== PREVIEW_NS.diagramDrawing || inner.local !== 'dataModelExt') continue;
      const id = attr(inner, 'relId');
      if (fallbackId === undefined) fallbackId = id;
      else if (id !== fallbackId) fallbackAmbiguous = true;
    }
  };
  for (const list of root.children) {
    if (list.type !== 'element') continue;
    if (isDgm(list, 'ptLst')) ptLists += 1;
    if (isDgm(list, 'ptLst') || isDgm(list, 'cxnLst')) {
      // After the limit, a later list is not read at all.
      if (truncated && items >= limits.maxDiagramItems) continue;
      for (const el of list.children) {
        if (el.type !== 'element') continue;
        // The item past the limit is the one read that shows that the model holds more.
        if (!item(el)) {
          truncated = true;
          break;
        }
      }
    } else if (isDgm(list, 'extLst')) {
      for (const ext of list.children) {
        if (ext.type !== 'element') continue;
        extensions += 1;
        // Past the limit the reader cannot tell which extension names the fallback.
        if (extensions > MAX_EXTENSIONS) {
          fallbackAmbiguous = true;
          break;
        }
        extension(ext);
      }
    }
  }
  if (ptLists !== 1) return refused('malformed', xml.partName);
  return {
    nodes,
    connections,
    texts,
    truncated,
    ...(fallbackId === undefined ? {} : { fallbackId }),
    fallbackAmbiguous,
  };
}

/** The fallback drawing that `id` names, checked: its root is the drawing of the extension. */
function fallbackOf(
  { pkg, drawingPart }: DiagramTarget['owner'],
  cache: DrawingPreviewCache,
  model: ModelRead
): DiagramPreview['fallback'] {
  if (model.fallbackAmbiguous) return refused('unreadable', drawingPart);
  const id = model.fallbackId;
  if (id === undefined) return 'absent';
  const part = relatedPart(pkg, drawingPart, id, [PREVIEW_REL.diagramDrawing]);
  if (isRefusal(part)) return part;
  const xml = cache.xml(part.part);
  if (isRefusal(xml)) return xml;
  if (xml.root.ns !== PREVIEW_NS.diagramDrawing || xml.root.local !== 'drawing')
    return refused('wrong-root', part.partName);
  return { partName: part.partName };
}

type DiagramTarget = Extract<FrameTarget, { kind: 'diagram' }>;

/**
 * The stored preview of a diagram frame, or the refusal of its data part. Every part comes from
 * the package and the drawing part that resolved `target` (`target.owner`), so the node text
 * and the fallback drawing are always of one workbook. The data model is read once for each
 * part and kept in `cache`.
 */
export function diagramPreview(
  cache: DrawingPreviewCache,
  target: DiagramTarget
): DiagramPreview | PreviewRefusal {
  const model = cache.derived(target.data.part, 'diagram', (xml) => readModel(xml, cache.limits));
  if (isRefusal(model)) return model;
  const missing: Companion[] = [];
  const unreadable: Companion[] = [];
  const parts: readonly (readonly [Companion, RelatedPart | PreviewRefusal])[] = [
    ['layout', target.layout],
    ['style', target.style],
    ['colors', target.colors],
  ];
  for (const [name, part] of parts) {
    if (isRefusal(part)) {
      missing.push(name);
      continue;
    }
    const xml = cache.xml(part.part);
    if (isRefusal(xml) || !isDgm(xml.root, COMPANION_ROOT[name])) unreadable.push(name);
  }
  return {
    kind: 'diagram',
    freshness: 'stored',
    dataPart: target.data.partName,
    fallback: fallbackOf(target.owner, cache, model),
    nodes: model.nodes,
    connections: model.connections,
    texts: model.texts,
    missing,
    unreadable,
    truncated: model.truncated,
  };
}

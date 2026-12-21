// The inventory of a workbook file before any edit: the package variant that opens, the content
// that a save keeps without support, and the typed refusal of a file that the engine does not
// open. Nothing here converts a file or guesses a format: an unsupported variant is a refusal.
//
// The variants are the main-part content types of ECMA-376 Part 1, 12.3.23 (Workbook Part:
// workbook and template), and their macro-enabled forms (`main-part-type.ts`). A package whose
// main part is in the Strict namespace, a binary workbook, or an add-in is refused. A compound
// file (an encrypted package or a binary workbook of another format) is not a ZIP package
// (ECMA-376 Part 2, 7, Physical package model), so it is refused before the ZIP read.
//
// The kept content is named by the relationship types of the parts that the engine never runs
// or loads: External Workbook References (Part 1, 12.3.9), Connections (12.3.4), Query Table
// (12.3.14), Embedded Object (15.2.10), Embedded Package (15.2.11), Embedded Control Persistence
// (15.2.9), and Custom XML Data Storage (15.2.5). Tables (12.3.21), pivot tables (12.3.11),
// charts (14.2.1), comments (12.3.3) and drawings (12.3.8) are kept too. A package with a
// Digital Signature XML Signature part (Part 2, 10.4.3: the target of a signature relationship
// of Annex E, Table E.3) is signed: a save writes the signed parts again, so it breaks each
// signature. The inventory reports the refusal `signed-package` for a save over the signed
// source. A Digital Signature Origin part alone (10.4.2) is optional and signs nothing.
//
// The work is bounded by the read: the ZIP caps and the XML caps of `readXlsx`. The compound
// file check reads at most `COMPOUND_SCAN_BYTES` of the input.

import { readZip, DEFAULT_ZIP_LIMITS, type ZipLimits } from '@eigenpal/ooxml-core';
import { NS } from '../package/namespaces.ts';
import { EXTENSION_CHART_REL } from '../package/chart-relationship.ts';
import { parseXmlPart } from '../package/tree.ts';
import {
  contentTypeOf,
  decodeXml,
  readXlsx,
  type PackageRejection,
  type XlsxPackage,
} from '../package/package.ts';
import { attr, children } from '../package/query.ts';
import { isMacroEnabledType, isTemplateType } from '../package/main-part-type.ts';
import { workbookBytes } from '../package/workbook-bytes.ts';
import { workbookIndex } from '../workbook/workbook-index.ts';

/**
 * The package variant of a file that opens: a workbook or a template, macro-enabled or not.
 *
 * @public
 */
export type WorkbookFileVariant = 'workbook' | 'template' | 'macroWorkbook' | 'macroTemplate';

/**
 * Why a file does not open. The engine converts none of them.
 *
 * - `encrypted-package`: a compound file that holds an encrypted package.
 * - `compound-file`: another compound file, such as a binary workbook of an older format.
 * - `not-a-package`: the bytes are not a ZIP package.
 * - `damaged-package`: the ZIP archive, the content types, or a required XML part is damaged.
 * - `package-too-large`: the package passes a limit of the read.
 * - `binary-workbook`: the main part is a binary workbook part.
 * - `add-in`: the main part is an add-in.
 * - `strict-package`: the main part uses the Strict namespaces, which the engine does not edit.
 * - `not-a-workbook`: the package has no workbook main part.
 *
 * @public
 */
export type WorkbookFileRefusalCode =
  | 'encrypted-package'
  | 'compound-file'
  | 'not-a-package'
  | 'damaged-package'
  | 'package-too-large'
  | 'binary-workbook'
  | 'add-in'
  | 'strict-package'
  | 'not-a-workbook';

/**
 * Content that a save keeps without support.
 *
 * - `macros`, `external-links`, `data-connections`, `query-tables`, `embedded-objects`,
 *   `controls`, and `custom-xml` stay inert: the engine never runs, loads, or refreshes them.
 * - `tables`, `pivot-tables`, `charts`, `comments`, and `drawings` stay as they are. Edits that
 *   could break them are refused.
 * - `digital-signature`: a save breaks each signature.
 *
 * @public
 */
export type WorkbookFileFeature =
  | 'macros'
  | 'external-links'
  | 'data-connections'
  | 'query-tables'
  | 'embedded-objects'
  | 'controls'
  | 'custom-xml'
  | 'tables'
  | 'pivot-tables'
  | 'charts'
  | 'comments'
  | 'drawings'
  | 'digital-signature';

/**
 * How a save treats a feature: `inert` content is kept and never run or loaded, `kept` content
 * is kept as it is, and `breaks` content does not survive a save intact.
 *
 * @public
 */
export type WorkbookFeatureHandling = 'inert' | 'kept' | 'breaks';

/**
 * One kind of content in a file, with the number of relationships that name it.
 *
 * @public
 */
export interface WorkbookFileFeatureCount {
  readonly feature: WorkbookFileFeature;
  readonly handling: WorkbookFeatureHandling;
  readonly count: number;
}

/**
 * The inventory of a file that opens.
 *
 * @public
 */
export interface WorkbookFileInventory {
  readonly ok: true;
  readonly variant: WorkbookFileVariant;
  /** The kept content, in the order of `WORKBOOK_FILE_FEATURES`. Absent features are omitted. */
  readonly features: readonly WorkbookFileFeatureCount[];
  /** The parts of the package, and those of them that a save writes as read. */
  readonly parts: number;
  readonly partsKeptAsBytes: number;
  /** `signed-package` when a save would break a digital signature, else null. */
  readonly saveRefusal: 'signed-package' | null;
}

/**
 * The refusal of a file that does not open.
 *
 * @public
 */
export interface WorkbookFileRefusal {
  readonly ok: false;
  readonly code: WorkbookFileRefusalCode;
  /** The reason of the read, for logs. Never show it to users. */
  readonly detail?: string;
}

/** @public */
export type WorkbookFileInspection = WorkbookFileInventory | WorkbookFileRefusal;

/** The features, in the order of the inventory, with their handling. @public */
export const WORKBOOK_FILE_FEATURES: Readonly<
  Record<WorkbookFileFeature, WorkbookFeatureHandling>
> = Object.freeze({
  macros: 'inert',
  'external-links': 'inert',
  'data-connections': 'inert',
  'query-tables': 'inert',
  'embedded-objects': 'inert',
  controls: 'inert',
  'custom-xml': 'inert',
  tables: 'kept',
  'pivot-tables': 'kept',
  charts: 'kept',
  comments: 'kept',
  drawings: 'kept',
  'digital-signature': 'breaks',
});

/** The relationship type prefixes of the Transitional and the Strict conformance class. */
const DOC_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/';
const STRICT_DOC_REL = 'http://purl.oclc.org/ooxml/officeDocument/relationships/';
/** The Digital Signature relationship (ECMA-376 Part 2, Annex E, Table E.3). */
const SIGNATURE =
  'http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/signature';
/**
 * The relationship of a macro project. ECMA-376 does not define the part; it stays as bytes
 * (`main-part-type.ts`).
 */
const MACRO_PROJECT = 'http://schemas.microsoft.com/office/2006/relationships/vbaProject';

/** The feature of each relationship name after the document relationship prefix. */
const FEATURE_OF_REL: ReadonlyMap<string, WorkbookFileFeature> = new Map([
  ['externalLink', 'external-links'],
  ['connections', 'data-connections'],
  ['queryTable', 'query-tables'],
  ['oleObject', 'embedded-objects'],
  ['package', 'embedded-objects'],
  ['control', 'controls'],
  ['customXml', 'custom-xml'],
  ['table', 'tables'],
  ['pivotTable', 'pivot-tables'],
  ['chart', 'charts'],
  ['comments', 'comments'],
  ['drawing', 'drawings'],
]);

/** The feature that a relationship type names, or undefined. */
function featureOfRelationship(type: string): WorkbookFileFeature | undefined {
  if (type === SIGNATURE) return 'digital-signature';
  if (type === MACRO_PROJECT) return 'macros';
  if (type === EXTENSION_CHART_REL) return 'charts';
  const name = type.startsWith(DOC_REL)
    ? type.slice(DOC_REL.length)
    : type.startsWith(STRICT_DOC_REL)
      ? type.slice(STRICT_DOC_REL.length)
      : undefined;
  return name === undefined ? undefined : FEATURE_OF_REL.get(name);
}

/** The compound file signature: the first 8 bytes of every compound file. */
const COMPOUND_SIGNATURE = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];
/** The stream name of an encrypted package, in UTF-16LE, as a compound file directory holds it. */
const ENCRYPTED_STREAM = 'EncryptedPackage';
/** The most bytes that the encrypted package check reads. A larger file is a `compound-file`. */
export const COMPOUND_SCAN_BYTES = 8 * 1024 * 1024;

const startsWith = (bytes: Uint8Array, signature: readonly number[]): boolean =>
  bytes.length >= signature.length && signature.every((b, i) => bytes[i] === b);

/** Whether `bytes` holds `pattern` at `at`. */
function holdsAt(bytes: Uint8Array, pattern: readonly number[], at: number): boolean {
  for (let j = 0; j < pattern.length; j += 1) if (bytes[at + j] !== pattern[j]) return false;
  return true;
}

/** Whether the first `COMPOUND_SCAN_BYTES` of `bytes` hold the encrypted package stream name. */
function namesEncryptedStream(bytes: Uint8Array): boolean {
  const pattern: number[] = [];
  for (const ch of ENCRYPTED_STREAM) pattern.push(ch.charCodeAt(0), 0);
  const end = Math.min(bytes.length, COMPOUND_SCAN_BYTES) - pattern.length;
  for (let i = 0; i <= end; i += 1) if (holdsAt(bytes, pattern, i)) return true;
  return false;
}

/** A ZIP local file header or an empty archive's end record. */
const ZIP_SIGNATURES = [
  [0x50, 0x4b, 0x03, 0x04],
  [0x50, 0x4b, 0x05, 0x06],
];

/** The binary workbook and the add-in main-part content types. ECMA-376 defines neither. */
const BINARY_WORKBOOK = 'application/vnd.ms-excel.sheet.binary.macroenabled.main';
const ADD_IN = 'application/vnd.ms-excel.addin.macroenabled.main+xml';

/**
 * Inspect the bytes of a file before an open: the variant and kept content of a package that
 * opens, or the typed refusal of one that does not. Never throws, never converts. The read is
 * the bounded read of `readXlsx`, with `limits`.
 *
 * @public
 */
export function inspectWorkbookFile(
  source: Uint8Array | ArrayBuffer,
  limits: ZipLimits = DEFAULT_ZIP_LIMITS
): WorkbookFileInspection {
  const bytes = workbookBytes(source);
  if (startsWith(bytes, COMPOUND_SIGNATURE))
    return namesEncryptedStream(bytes)
      ? { ok: false, code: 'encrypted-package' }
      : { ok: false, code: 'compound-file' };
  if (!ZIP_SIGNATURES.some((s) => startsWith(bytes, s)))
    return { ok: false, code: 'not-a-package' };
  const read = readXlsx(bytes, limits);
  if (!read.ok) return refusalOf(read.error, bytes, limits);
  return inventoryOf(read.pkg);
}

/**
 * The inventory of a package that `readXlsx` read. A package with no workbook part gives the
 * refusal `not-a-workbook`.
 *
 * @public
 */
export function inspectWorkbookPackage(pkg: XlsxPackage): WorkbookFileInspection {
  return inventoryOf(pkg);
}

function inventoryOf(pkg: XlsxPackage): WorkbookFileInspection {
  const index = workbookIndex(pkg);
  if (!index) return { ok: false, code: 'not-a-workbook', detail: 'no workbook part' };
  const type = contentTypeOf(pkg, index.mainPart);
  const template = isTemplateType(type);
  const variant: WorkbookFileVariant = isMacroEnabledType(type)
    ? template
      ? 'macroTemplate'
      : 'macroWorkbook'
    : template
      ? 'template'
      : 'workbook';
  const counts = new Map<WorkbookFileFeature, number>();
  let keptAsBytes = 0;
  for (const part of pkg.parts.values()) {
    if (part.kind === 'binary') {
      keptAsBytes += 1;
      continue;
    }
    const root = part.xml.root;
    if (root.ns !== NS.rel || root.local !== 'Relationships') continue;
    for (const rel of children(root, { ns: NS.rel, local: 'Relationship' })) {
      const feature = featureOfRelationship(attr(rel, 'Type') ?? '');
      if (feature) counts.set(feature, (counts.get(feature) ?? 0) + 1);
    }
  }
  const features: WorkbookFileFeatureCount[] = [];
  for (const [feature, handling] of Object.entries(WORKBOOK_FILE_FEATURES) as [
    WorkbookFileFeature,
    WorkbookFeatureHandling,
  ][]) {
    const count = counts.get(feature);
    if (count) features.push({ feature, handling, count });
  }
  return {
    ok: true,
    variant,
    features,
    parts: pkg.parts.size,
    partsKeptAsBytes: keptAsBytes,
    saveRefusal: counts.has('digital-signature') ? 'signed-package' : null,
  };
}

function refusalOf(
  error: PackageRejection,
  bytes: Uint8Array,
  limits: ZipLimits
): WorkbookFileRefusal {
  switch (error.reason) {
    case 'zip':
      return error.detail === 'too-large' || error.detail === 'too-many-entries'
        ? { ok: false, code: 'package-too-large', detail: error.detail }
        : { ok: false, code: 'damaged-package', detail: error.detail };
    case 'no-content-types':
      return { ok: false, code: 'damaged-package', detail: error.reason };
    case 'xml':
      return { ok: false, code: 'damaged-package', detail: `${error.partName}: ${error.detail}` };
    case 'workbook':
      return { ok: false, code: 'package-too-large', detail: error.limit };
    case 'not-a-workbook': {
      const type = error.detail?.trim().toLowerCase();
      if (type === BINARY_WORKBOOK) return { ok: false, code: 'binary-workbook', detail: type };
      if (type === ADD_IN) return { ok: false, code: 'add-in', detail: type };
      if (strictPackage(bytes, limits))
        return { ok: false, code: 'strict-package', detail: error.detail ?? 'strict' };
      return {
        ok: false,
        code: 'not-a-workbook',
        ...(error.detail ? { detail: error.detail } : {}),
      };
    }
  }
}

/**
 * Whether the package relationships name the main part with the Strict relationship type
 * (`officeDocument` in the Strict namespace of ECMA-376 Part 1, 12.3.23). Read only on the
 * refusal path, with the same caps as the read.
 */
function strictPackage(bytes: Uint8Array, limits: ZipLimits): boolean {
  const zip = readZip(bytes, limits);
  if (!zip.ok) return false;
  for (const [name, data] of zip.entries) {
    if (name.toLowerCase() !== '/_rels/.rels') continue;
    const rels = parseXmlPart(name, decodeXml(data));
    if (!rels.ok) return false;
    return children(rels.part.root, { ns: NS.rel, local: 'Relationship' }).some(
      (rel) => attr(rel, 'Type') === `${STRICT_DOC_REL}officeDocument`
    );
  }
  return false;
}

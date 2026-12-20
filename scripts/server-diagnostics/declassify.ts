// The strict export of worker boundary diagnostics
// (`openspec/changes/server-workbook-calculation/diagnostics.md`, "Correlation without
// authority": "Never export tenant identifiers, grants, writer tokens, receipt keys or workbook
// addresses. Derive labels from a fixed catalog"; case 5: "Require zero disclosure across all
// outputs"). Test-side only.
//
// `declassify` copies a value through a closed schema: every object has exactly the fields that
// the schema names, every string is a member of a fixed list, every number is a bounded count or
// a finite nonnegative time, and every list has a cap. Anything else refuses the whole export
// with a fixed code. The refusal never echoes the input. The copy is built in schema order, so
// the export never carries a property that the input added, a getter or a prototype field. The
// serialized export stays within one diagnostic page.

import {
  ATTEMPT_SOURCES,
  AVAILABILITY,
  DIAGNOSTIC_LIMITS,
  DIAGNOSTIC_VERSION,
  FINDING_CODES,
  PHASE_CODES,
} from './catalog.ts';
import { END_CAUSES, EXIT_ATTRIBUTIONS } from './codes.ts';
import {
  CROSS_RULES,
  PROJECTION_REFUSALS,
  SUPERVISOR_PARTS,
  isolationSpec,
  supervisorSpecs,
  type CounterSpec,
  type Projection,
  type SupervisorPart,
  type SupervisorProjection,
} from './projection.ts';
import type { LossMarker } from './recorder.ts';
import type { Reconciliation } from './reconcile.ts';
import type { SinkStats } from './sinks.ts';
import { WRITER_SOURCES } from './writer-trace.ts';

/** A closed schema. */
export type Schema =
  | { readonly t: 'count' }
  | { readonly t: 'ms' }
  /** Microseconds that may be fractional, up to the largest safe integer. */
  | { readonly t: 'micros' }
  | { readonly t: 'bool' }
  | { readonly t: 'literal'; readonly value: number }
  | { readonly t: 'code'; readonly codes: readonly string[] }
  | { readonly t: 'nullable'; readonly of: Schema }
  | { readonly t: 'list'; readonly cap: number; readonly of: Schema }
  | { readonly t: 'object'; readonly fields: Readonly<Record<string, Schema>> }
  /** An object whose keys are a subset of `keys`, each with the same schema. */
  | { readonly t: 'map'; readonly keys: readonly string[]; readonly of: Schema }
  /** One of several object schemas, chosen by the code of the field `tag`. */
  | {
      readonly t: 'union';
      readonly tag: string;
      readonly variants: Readonly<Record<string, Schema>>;
    };

export const DECLASSIFY_REFUSALS = [
  'not-object',
  'unknown-field',
  'missing-field',
  'invalid-value',
  'over-cap',
  'too-large',
] as const;
export type DeclassifyRefusal = (typeof DECLASSIFY_REFUSALS)[number];

export type DeclassifyResult =
  | { readonly ok: true; readonly json: string; readonly bytes: number }
  | { readonly ok: false; readonly reason: DeclassifyRefusal };

class Refused {
  constructor(readonly reason: DeclassifyRefusal) {}
}

const isPlain = (v: unknown): v is Record<string, unknown> =>
  v !== null &&
  typeof v === 'object' &&
  !Array.isArray(v) &&
  (Object.getPrototypeOf(v) === Object.prototype || Object.getPrototypeOf(v) === null);

/** Reads an own data property only. A getter or an inherited value refuses. */
function own(obj: Record<string, unknown>, key: string): unknown {
  const d = Object.getOwnPropertyDescriptor(obj, key);
  if (d === undefined) return undefined;
  if (!('value' in d)) throw new Refused('invalid-value');
  return d.value;
}

function copy(schema: Schema, value: unknown): unknown {
  switch (schema.t) {
    case 'count':
      if (typeof value === 'number' && Number.isSafeInteger(value) && value >= 0) return value;
      throw new Refused('invalid-value');
    case 'ms':
      if (typeof value === 'number' && Number.isFinite(value) && value >= 0) return value;
      throw new Refused('invalid-value');
    case 'micros':
      if (
        typeof value === 'number' &&
        Number.isFinite(value) &&
        value >= 0 &&
        value <= Number.MAX_SAFE_INTEGER
      )
        return value;
      throw new Refused('invalid-value');
    case 'bool':
      if (typeof value === 'boolean') return value;
      throw new Refused('invalid-value');
    case 'literal':
      if (value === schema.value) return value;
      throw new Refused('invalid-value');
    case 'code':
      if (typeof value === 'string' && schema.codes.includes(value)) return value;
      throw new Refused('invalid-value');
    case 'nullable':
      return value === null ? null : copy(schema.of, value);
    case 'list': {
      if (!Array.isArray(value)) throw new Refused('invalid-value');
      if (value.length > schema.cap) throw new Refused('over-cap');
      const out: unknown[] = [];
      for (let i = 0; i < value.length; i += 1) {
        if (!Object.hasOwn(value, i)) throw new Refused('invalid-value');
        out.push(copy(schema.of, value[i]));
      }
      return out;
    }
    case 'object': {
      if (!isPlain(value)) throw new Refused('not-object');
      for (const key of Reflect.ownKeys(value))
        if (typeof key !== 'string' || !Object.hasOwn(schema.fields, key))
          throw new Refused('unknown-field');
      const out: Record<string, unknown> = {};
      for (const [key, fs] of Object.entries(schema.fields)) {
        if (!Object.hasOwn(value, key)) throw new Refused('missing-field');
        out[key] = copy(fs, own(value, key));
      }
      return out;
    }
    case 'map': {
      if (!isPlain(value)) throw new Refused('not-object');
      const out: Record<string, unknown> = {};
      for (const key of Reflect.ownKeys(value))
        if (typeof key !== 'string' || !schema.keys.includes(key))
          throw new Refused('unknown-field');
      // In the order of the fixed key list, never the order of the input.
      for (const key of schema.keys)
        if (Object.hasOwn(value, key)) out[key] = copy(schema.of, own(value, key));
      return out;
    }
    case 'union': {
      if (!isPlain(value)) throw new Refused('not-object');
      const tag = own(value, schema.tag);
      if (typeof tag !== 'string' || !Object.hasOwn(schema.variants, tag))
        throw new Refused('invalid-value');
      return copy(schema.variants[tag]!, value);
    }
  }
}

/** Copies `value` through `schema` and serializes it, or refuses with a fixed code. */
export function declassify(schema: Schema, value: unknown): DeclassifyResult {
  let out: unknown;
  try {
    out = copy(schema, value);
  } catch (e) {
    return { ok: false, reason: e instanceof Refused ? e.reason : 'invalid-value' };
  }
  const json = JSON.stringify(out);
  if (json.length > DIAGNOSTIC_LIMITS.pageBytes) return { ok: false, reason: 'too-large' };
  return { ok: true, json, bytes: json.length };
}

const count: Schema = { t: 'count' };
const nullableCount: Schema = { t: 'nullable', of: count };
const nullableMs: Schema = { t: 'nullable', of: { t: 'ms' } };
const nullableMicros: Schema = { t: 'nullable', of: { t: 'micros' } };
const code = (codes: readonly string[]): Schema => ({ t: 'code', codes });

/** The closed schema of one projection through `spec`. */
export function projectionSchema(spec: CounterSpec): Schema {
  const ruleIds = [
    ...Object.values(spec.lists).flatMap((l) => l.rules.map((r) => r.id)),
    ...spec.rules.map((r) => r.id),
  ];
  const fieldNames = [
    ...spec.scalars,
    ...Object.entries(spec.tables).flatMap(([t, keys]) => keys.map((k) => `${t}.${k}`)),
    ...Object.keys(spec.lists),
  ];
  // A counter of milliseconds or of fractional CPU microseconds keeps its unit: the schema
  // accepts a fraction only there.
  const unit = (name: string): Schema =>
    spec.ms?.includes(name)
      ? nullableMs
      : spec.micros?.includes(name)
        ? nullableMicros
        : nullableCount;
  const tables: Record<string, Schema> = {};
  for (const [name, keys] of Object.entries(spec.tables))
    tables[name] = {
      t: 'object',
      fields: Object.fromEntries(keys.map((k) => [k, unit(`${name}.${k}`)])),
    };
  const lists: Record<string, Schema> = {};
  for (const [name, list] of Object.entries(spec.lists)) {
    const tallies: Record<string, Schema> = {};
    for (const [field, fs] of Object.entries(list.fields))
      if (fs.kind === 'code') tallies[field] = { t: 'map', keys: [...fs.codes, 'null'], of: count };
    lists[name] = {
      t: 'nullable',
      of: { t: 'object', fields: { records: count, tallies: { t: 'object', fields: tallies } } },
    };
  }
  const full: Schema = {
    t: 'object',
    fields: {
      status: code(['complete', 'partial']),
      scalars: {
        t: 'object',
        fields: Object.fromEntries(spec.scalars.map((s) => [s, unit(s)])),
      },
      tables: { t: 'object', fields: tables },
      lists: { t: 'object', fields: lists },
      rules: {
        t: 'list',
        cap: ruleIds.length,
        of: {
          t: 'object',
          fields: {
            id: code(ruleIds),
            outcome: code(['pass', 'fail', 'unavailable']),
            failures: count,
          },
        },
      },
      problems: {
        t: 'list',
        cap: fieldNames.length,
        of: {
          t: 'object',
          fields: { code: code(['missing-counter', 'saturated']), field: code(fieldNames) },
        },
      },
    },
  };
  return {
    t: 'union',
    tag: 'status',
    variants: {
      complete: full,
      partial: full,
      refused: {
        t: 'object',
        fields: { status: code(['refused']), refusal: code(PROJECTION_REFUSALS) },
      },
    },
  };
}

/** The closed schema of one diagnostic export, with the projection specs that it may carry. */
/** The specs of the projections that one export may carry. */
export interface ExportSpecs {
  readonly isolation: CounterSpec;
  readonly supervisor: Readonly<Record<SupervisorPart, CounterSpec>>;
}

/** The specs of a run with `maxWorkers` worker slots. */
export const exportSpecs = (maxWorkers: number): ExportSpecs =>
  Object.freeze({ isolation: isolationSpec(maxWorkers), supervisor: supervisorSpecs(maxWorkers) });

/** The closed schema of one `projectSupervisor` result. */
export function supervisorProjectionSchema(
  specs: Readonly<Record<SupervisorPart, CounterSpec>>
): Schema {
  const ids = CROSS_RULES.map((r) => r.id);
  const full: Schema = {
    t: 'object',
    fields: {
      status: code(['complete', 'partial']),
      parts: {
        t: 'object',
        fields: Object.fromEntries(SUPERVISOR_PARTS.map((p) => [p, projectionSchema(specs[p])])),
      },
      cross: {
        t: 'list',
        cap: ids.length,
        of: {
          t: 'object',
          fields: {
            id: code(ids),
            outcome: code(['pass', 'fail', 'unavailable']),
            failures: count,
          },
        },
      },
    },
  };
  return {
    t: 'union',
    tag: 'status',
    variants: {
      complete: full,
      partial: full,
      refused: {
        t: 'object',
        fields: { status: code(['refused']), refusal: code(PROJECTION_REFUSALS) },
      },
    },
  };
}

export function exportSchema(specs: ExportSpecs): Schema {
  return {
    t: 'object',
    fields: {
      version: { t: 'literal', value: DIAGNOSTIC_VERSION },
      complete: { t: 'bool' },
      loss: {
        t: 'object',
        fields: { events: count, bytes: count, refused: count, unclocked: count },
      },
      findings: {
        t: 'list',
        cap: DIAGNOSTIC_LIMITS.findings,
        of: { t: 'object', fields: { code: code(FINDING_CODES), seq: nullableCount } },
      },
      moreFindings: count,
      jobs: {
        t: 'list',
        cap: DIAGNOSTIC_LIMITS.jobs,
        of: {
          t: 'object',
          fields: {
            job: count,
            attempts: count,
            lastPhase: { t: 'nullable', of: code(PHASE_CODES) },
            lastAttempt: nullableCount,
            lastAttemptSource: { t: 'nullable', of: code(ATTEMPT_SOURCES) },
            end: { t: 'nullable', of: code(END_CAUSES) },
            provenExit: { t: 'nullable', of: code(EXIT_ATTRIBUTIONS) },
            cpuUsefulMicros: nullableCount,
            cpuDiscardedMicros: nullableCount,
            supersededBy: nullableCount,
            workerEvidence: code(AVAILABILITY),
          },
        },
      },
      moreJobs: count,
      totals: {
        t: 'object',
        fields: {
          cpuUsefulMicros: nullableCount,
          cpuDiscardedMicros: nullableCount,
          handoffs: count,
          lostEvents: count,
          workerRecords: count,
          memoryPeakMaxBytes: nullableCount,
          peaksUnavailable: count,
          elapsedUnavailable: count,
          workerOperations: count,
          workerElapsedMeasured: count,
          workerElapsedUnavailable: count,
          workerInterrupted: count,
          workerElapsedMaxMs: { t: 'nullable', of: { t: 'ms' } },
          workerWorkUnits: count,
          opens: count,
          writerWork: {
            t: 'nullable',
            of: {
              t: 'object',
              fields: {
                attempts: count,
                stopped: count,
                mutations: count,
                noOps: count,
                delivered: count,
                interrupted: count,
                bytes: count,
                released: count,
              },
            },
          },
          writer: {
            t: 'object',
            fields: {
              source: code(WRITER_SOURCES),
              accepted: count,
              noOps: count,
              duplicates: count,
              refusals: count,
              appends: count,
              saved: count,
              saveRefusals: count,
              replays: count,
              losses: count,
            },
          },
        },
      },
      projections: {
        t: 'object',
        fields: {
          isolation: { t: 'nullable', of: projectionSchema(specs.isolation) },
          supervisor: { t: 'nullable', of: supervisorProjectionSchema(specs.supervisor) },
        },
      },
      sinks: {
        t: 'object',
        fields: { events: count, unreadable: count, overflow: count },
      },
    },
  };
}

/** The export of one run: its reconciliation, its loss marker and its counter projections. */
export function exportRun(
  specs: ExportSpecs,
  run: {
    readonly reconciliation: Reconciliation;
    readonly loss: LossMarker;
    readonly isolation: Projection | null;
    readonly supervisor: SupervisorProjection | null;
    /** The sum of the stats of every sink that fed the recorder. */
    readonly sinks?: SinkStats;
  }
): DeclassifyResult {
  const r = run.reconciliation;
  const sinks = run.sinks ?? { events: 0, unreadable: 0, overflow: 0 };
  // A refused or partial projection, a failed loss rule, or a sink overflow makes the export
  // incomplete. A failed loss rule means an owner dropped a diagnostic event.
  const lossRules =
    run.supervisor === null || run.supervisor.status === 'refused'
      ? []
      : Object.values(run.supervisor.parts).flatMap((p) =>
          p.status === 'refused' ? [] : p.rules.filter((x) => x.id.endsWith('-delivered'))
        );
  const projectionsComplete =
    [run.isolation, run.supervisor].every((p) => p === null || p.status === 'complete') &&
    lossRules.every((x) => x.outcome === 'pass') &&
    sinks.unreadable === 0 &&
    sinks.overflow === 0;
  return declassify(exportSchema(specs), {
    version: DIAGNOSTIC_VERSION,
    complete: r.complete && projectionsComplete,
    loss: run.loss,
    findings: r.findings,
    moreFindings: r.moreFindings,
    jobs: r.jobs,
    moreJobs: r.moreJobs,
    totals: r.totals,
    projections: { isolation: run.isolation, supervisor: run.supervisor },
    sinks: { events: sinks.events, unreadable: sinks.unreadable, overflow: sinks.overflow },
  });
}

/**
 * The occurrences of each synthetic secret in `text`: each string, and the decimal text of each
 * number. A test plants distinct secrets in inputs, malformed requests and error paths, and
 * requires zero.
 */
export function disclosureCount(
  text: string,
  secrets: { readonly strings?: readonly string[]; readonly numbers?: readonly number[] }
): number {
  let found = 0;
  const needles = [...(secrets.strings ?? []), ...(secrets.numbers ?? []).map((n) => String(n))];
  for (const needle of needles) {
    if (needle.length === 0) continue;
    for (let i = text.indexOf(needle); i !== -1; i = text.indexOf(needle, i + 1)) found += 1;
  }
  return found;
}

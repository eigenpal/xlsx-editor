/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Connected calculation has a single budget per job. The isolated engine
// uses its own per-pass caps. A request cannot obtain more work by dividing
// its inputs into scopes, replacing bindings or retrying a failed pass.
import {
  CalculationStopped,
  MAX_BUILD_CODE_UNITS,
  MAX_FORMULA_CELLS,
  MAX_GRAPH_REFERENCES,
  MAX_RUN_STEPS,
} from '../formula-engine/engine-limits';

// Initial resident profile for the sparse study in server-workbook-calculation,
// validation §Scale. Eight ordinary passes hold its 100,000 formula points.
// Reference visits include insertion, overlap checks and point index walks.
// The live worker has independent memory and process time ceilings.
export const GRAPH_PASSES = 8;
export const GRAPH_LIMITS = Object.freeze({
  formulas: GRAPH_PASSES * MAX_FORMULA_CELLS,
  codeUnits: GRAPH_PASSES * MAX_BUILD_CODE_UNITS,
  references: GRAPH_PASSES * MAX_GRAPH_REFERENCES,
  visits: 8 * GRAPH_PASSES * MAX_RUN_STEPS,
});
export type GraphLimits = typeof GRAPH_LIMITS;
export type GraphResource = keyof GraphLimits;
export type GraphFailure =
  GraphResource | 'cancelled' | 'invalid-source' | 'precision-unverified' | 'unstable-reads';

export class GraphStopped extends CalculationStopped {
  constructor(readonly reason: GraphFailure) {
    super(reason);
  }
}

/** Internal job meter. A failed operation invalidates its unpublished index. */
export class GraphBudget {
  readonly limits: GraphLimits;
  formulas = 0;
  codeUnits = 0;
  references = 0;
  visits = 0;
  constructor(
    lower: Partial<GraphLimits> = {},
    private readonly signal?: AbortSignal
  ) {
    const ceiling = (key: GraphResource) => {
      const n = lower[key] === undefined ? GRAPH_LIMITS[key] : lower[key];
      if (!Number.isSafeInteger(n) || n < 0 || n > GRAPH_LIMITS[key]) throw new GraphStopped(key);
      return n;
    };
    this.limits = Object.freeze({
      formulas: ceiling('formulas'),
      codeUnits: ceiling('codeUnits'),
      references: ceiling('references'),
      visits: ceiling('visits'),
    });
  }

  check(): void {
    if (this.signal?.aborted) throw new GraphStopped('cancelled');
  }

  readonly step = (): void => {
    if (this.visits >= this.limits.visits) throw new GraphStopped('visits');
    this.visits++;
    if ((this.visits & 255) === 0) this.check();
  };

  charge(kind: 'formula-cells' | 'build-code-units' | 'graph-references', units: number): void {
    const key =
      kind === 'formula-cells'
        ? 'formulas'
        : kind === 'build-code-units'
          ? 'codeUnits'
          : 'references';
    if (!Number.isSafeInteger(units) || units < 0 || units > this.limits[key] - this[key])
      throw new GraphStopped(key);
    this[key] += units;
  }

  work(): GraphLimits {
    return {
      formulas: this.formulas,
      codeUnits: this.codeUnits,
      references: this.references,
      visits: this.visits,
    };
  }
}

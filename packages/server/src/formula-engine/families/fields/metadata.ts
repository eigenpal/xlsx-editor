/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// A scalar cache (x:v, ST_Xstring, ECMA-376 Part 1, 18.3.1.96) cannot
// express fields, preferred formats or icons. Keep them on a private
// copy while an expression consumes them. A rich value that reaches the
// cell boundary is refused before any bytes or results are published.
import {
  unsupported,
  type CalculatedValue,
  type Unsupported,
} from '../../../formula/formula-values';

export type Item = { readonly name: string; readonly value: CalculatedValue };
export interface Properties {
  readonly display?: string;
  readonly fields?: ReadonlyMap<string, Item>;
  readonly icon?: number | undefined;
  readonly format?: string | undefined;
}
const tag = Symbol('calculated properties');
export type Receiver = CalculatedValue | Unsupported;
export function properties(v: unknown): Properties | undefined {
  return v !== null && typeof v === 'object' && tag in v
    ? (v as { [tag]: Properties })[tag]
    : undefined;
}
export const entity = (v: unknown) => properties(v)?.display !== undefined;
export function attach(value: Receiver, attributes: Properties): Receiver {
  const basic = plain(value);
  if (
    attributes.display === undefined &&
    !attributes.fields?.size &&
    attributes.icon === undefined &&
    attributes.format === undefined
  )
    return basic;
  const copy = { ...basic, [tag]: attributes };
  return copy;
}

// An entity has no ordinary scalar representation (18.17.2.6). Default
// to refusal for every consumer that does not explicitly handle it.
export function plain(v: Receiver): Receiver {
  if (!properties(v)) return v;
  switch (v.kind) {
    case 'number':
      return { kind: 'number', value: v.value };
    case 'string':
      return { kind: 'string', text: v.text };
    case 'boolean':
      return { kind: 'boolean', value: v.value };
    case 'error':
      return { kind: 'error', code: v.code };
    case 'unsupported':
      return unsupported('function-not-calculated', 'ENTITY');
  }
}
export function cellResult<T extends Receiver>(v: T): T | Unsupported {
  return properties(v) ? unsupported('function-not-calculated', 'ENTITY') : v;
}

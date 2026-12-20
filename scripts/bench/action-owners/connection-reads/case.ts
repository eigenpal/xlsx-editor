import type { Site, State } from './sites.ts';

export interface Control {
  readonly name: string;
  readonly expected: object;
  readonly actual: object;
}

export interface Probe {
  readonly site: Site;
  readonly state: State;
  readonly variant: string;
  readonly books: readonly Uint8Array[];
  readonly args: object;
  readonly expected: object;
  readonly actual: object;
  readonly controls: readonly Control[];
}

// The cases use only the ordinary data properties of their own generated package.
// Keep the descriptor intact outside each synchronous measurement.
export function countProperty<T extends object, K extends keyof T>(
  obj: T,
  key: K,
  read: () => void
): () => void {
  const descriptor = Object.getOwnPropertyDescriptor(obj, key);
  if (!descriptor || !descriptor.configurable || !('value' in descriptor))
    throw new Error('probe-property');
  Object.defineProperty(obj, key, {
    configurable: true,
    enumerable: descriptor.enumerable,
    get() {
      read();
      return descriptor.value;
    },
  });
  return () => Object.defineProperty(obj, key, descriptor);
}

// Capture actual lookup keys, including cache hits. Only this fixture owns the map.
export function countLookups<K, V>(map: ReadonlyMap<K, V>, keys: K[]) {
  const descriptor = Object.getOwnPropertyDescriptor(map, 'get');
  const get = map.get;
  Object.defineProperty(map, 'get', {
    configurable: true,
    value: (key: K) => {
      keys.push(key);
      return get.call(map, key);
    },
  });
  return () => {
    if (descriptor) Object.defineProperty(map, 'get', descriptor);
    else Reflect.deleteProperty(map, 'get');
  };
}

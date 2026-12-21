// The adapter and build profile names of the response checks, in one module with no import, so
// the report validator loads no build tool.

export const ADAPTERS = ['react', 'vue'] as const;
export type AdapterName = (typeof ADAPTERS)[number];

export const PROFILES = ['production', 'instrumented'] as const;
export type BuildProfile = (typeof PROFILES)[number];

/** The viewport of every page: small, so each frame decodes fast. A report names exactly this. */
export const VIEWPORT = Object.freeze({ width: 900, height: 600 });

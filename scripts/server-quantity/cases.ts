// Both cases use the same fixed input and the production writer.
export const CASE_IDS = Object.freeze(['quantity-manual', 'quantity-recover'] as const);
export type QuantityCaseId = (typeof CASE_IDS)[number];
export const EVIDENCE_SCHEMA = 'server-quantity-evidence/1';

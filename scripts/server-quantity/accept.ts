// Acceptance for one isolated quantity run (server-workbook-calculation tasks 3.7 and 8.3;
// `openspec/changes/workbook-pro-modules/acceptance.md`, case `quantity.manual`). The launcher
// report proves the launcher checks and the cleanup, and seals the digest of the evidence bytes
// that it collected. The evidence proves the quantity runs. Their pins and profiles must match.
// Successful synthetic tests are separate from this check of a controlled run.
import { createHash } from 'node:crypto';
import type { Checkout } from '../server-isolation/checkout';
import { MAX_STUDY_EVIDENCE_BYTES } from '../server-isolation/study-envelope';
import { own, rec } from '../server-limits/json';
import { reportGaps } from '../server-limits/merge';
import { PROFILE_ID, profileSha256 } from '../server-calculation/profile';
import { checkQuantityEvidence } from './evidence';

export function acceptQuantity(bytes: Uint8Array, report: unknown, checkout: Checkout) {
  if (!(bytes instanceof Uint8Array) || bytes.byteLength > MAX_STUDY_EVIDENCE_BYTES)
    return { accepted: false, gaps: [{ code: 'evidence-size' }] };
  // The launcher seals the digest of exactly the bytes that it collected in this run.
  if (createHash('sha256').update(bytes).digest('hex') !== own(rec(report), 'evidenceSha256'))
    return { accepted: false, gaps: [{ code: 'evidence-mismatch' }] };
  let evidence: unknown;
  try {
    evidence = JSON.parse(new TextDecoder('utf-8', { fatal: true }).decode(bytes));
  } catch {
    return { accepted: false, gaps: [{ code: 'evidence-malformed' }] };
  }
  const profile = { id: PROFILE_ID, sha256: profileSha256() };
  const expected = { profile, pins: own(rec(evidence), 'pins') };
  const launcher = reportGaps(rec(report), expected, 'quantity');
  const pins = own(rec(report), 'pins');
  const check = checkQuantityEvidence(evidence, pins);
  const gaps: { code: string; case?: string; field?: string }[] = [...launcher, ...check.gaps];
  if (checkout.commit === null || checkout.commit !== own(rec(pins), 'commit'))
    gaps.push({ code: 'commit-mismatch' });
  if (checkout.dirty) gaps.push({ code: 'tree-dirty' });
  return { accepted: gaps.length === 0 && check.accepted, gaps };
}

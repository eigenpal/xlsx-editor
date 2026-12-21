// Acceptance for one isolated workbook read run. The report proves the launcher checks and
// cleanup. The observations prove the workbook operations. Their six pins and profiles must
// match. Successful synthetic tests are separate from this check of a controlled run.
import { createHash } from 'node:crypto';
import { MAX_STUDY_EVIDENCE_BYTES } from '../server-isolation/study-envelope';
import type { Checkout } from '../server-isolation/checkout';
import { own, rec } from '../server-limits/json';
import { reportGaps } from '../server-limits/merge';
import { checkWorkbookEvidence } from './evidence';
import { PROFILE_ID, profileSha256 } from './profile';

export function acceptWorkbook(bytes: Uint8Array, report: unknown, checkout: Checkout) {
  if (!(bytes instanceof Uint8Array) || bytes.byteLength > MAX_STUDY_EVIDENCE_BYTES)
    return { accepted: false, gaps: [{ code: 'evidence-size' }] };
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
  const launcher = reportGaps(rec(report), expected, 'workbook');
  const pins = own(rec(report), 'pins');
  const check = checkWorkbookEvidence(evidence, pins);
  const gaps: { code: string; case?: string; field?: string }[] = [...launcher, ...check.gaps];
  if (checkout.commit === null || checkout.commit !== own(rec(pins), 'commit'))
    gaps.push({ code: 'commit-mismatch' });
  if (checkout.dirty) gaps.push({ code: 'tree-dirty' });
  return { accepted: gaps.length === 0 && check.accepted, gaps };
}

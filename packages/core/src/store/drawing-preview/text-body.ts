// The visible text of a DrawingML text body (`a:CT_TextBody`), for the title of a chart
// (`c:rich`, 21.2.2.156) and the text of a diagram node (`dgm:t`, 21.4.3.8). The reader follows
// the content model and nothing else:
//
// - A text body holds `a:bodyPr` (21.1.2.1.1), an optional `a:lstStyle`, and one or more
//   `a:p` (`CT_TextParagraph`, 21.1.2.2.6). Paragraphs are separated by a line feed.
// - A paragraph holds an optional `a:pPr`, then runs of `EG_TextRun`: `a:r` (`CT_RegularTextRun`,
//   21.1.2.3.8), `a:br` (`CT_TextLineBreak`, 21.1.2.2.1), and `a:fld` (`CT_TextField`,
//   21.1.2.2.4), then an optional `a:endParaRPr` (21.1.2.2.3).
// - The text of a run or a field is its direct `a:t` (21.1.2.3.11), as stored. A field keeps
//   the text that the file stores: the reader never computes it. A line break is a line feed.
//
// Properties are never text: the reader does not enter `a:rPr` (21.1.2.3.9), `a:pPr`, or any
// extension list, so text that an extension holds never becomes visible text.

import type { Element } from '../package/tree.ts';
import { NS } from '../package/namespaces.ts';

const isA = (el: Element, local: string) => el.ns === NS.a && el.local === local;

/** The direct `a:t` text of a run or a field. */
function runText(run: Element): string {
  let out = '';
  for (const c of run.children)
    if (c.type === 'element' && isA(c, 't'))
      for (const t of c.children) if (t.type === 'text') out += t.value;
  return out;
}

/**
 * The text of a text body, cut at `max` code units, and whether it was cut. The walk stops as
 * soon as the text passes `max`, so its cost is bounded by the limit and by the part size.
 */
export function textBodyText(body: Element, max: number): { text: string; cut: boolean } {
  let out = '';
  let paragraphs = 0;
  for (const p of body.children) {
    if (out.length > max) break;
    if (p.type !== 'element' || !isA(p, 'p')) continue;
    if (paragraphs > 0) out += '\n';
    paragraphs += 1;
    for (const run of p.children) {
      if (out.length > max) break;
      if (run.type !== 'element') continue;
      if (isA(run, 'r') || isA(run, 'fld')) out += runText(run);
      else if (isA(run, 'br')) out += '\n';
    }
  }
  return out.length > max ? { text: out.slice(0, max), cut: true } : { text: out, cut: false };
}

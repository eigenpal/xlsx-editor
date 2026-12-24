/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Inspect x:f (CT_CellFormula, 18.3.1.40) without reading a stored value.
// Read phonetic annotations only from a trusted x:is (18.3.1.53) or x:si
// (CT_Rst, 18.4.8) through the same x:sst check as ordinary text (18.4.9).
import { attr, decodeXstring, NS, type Element } from '@xlsx-editor.dev/core/store';
import { cellStringItem } from '@xlsx-editor.dev/core/cascade';
import type { CellSource, FormulaType, SheetId } from '../formula-engine/source';
import type { RunCounter } from '../formula-engine/engine-limits';
import { valueOpaque, type SnapshotState } from './snapshot';

interface Position {
  readonly protected: boolean;
  readonly element: Element | undefined;
  readonly formula: { readonly text: string; readonly type: FormulaType } | null | undefined;
}

export function inspectPositions(
  state: SnapshotState,
  at: (id: SheetId, row: number, col: number) => Position | undefined
): Pick<CellSource, 'inspectFormula' | 'phonetic'> {
  return {
    inspectFormula(sheet, row, col) {
      const position = at(sheet, row, col);
      if (!position) return undefined;
      const { formula } = position;
      if (formula === undefined) return null;
      if (!formula) return undefined;
      return {
        text: position.protected ? '' : formula.text,
        type: formula.type,
        protected: position.protected,
      };
    },
    phonetic(sheet, row, col, counter) {
      const position = at(sheet, row, col);
      const cell = position?.element;
      // Never read a formula cache or value metadata as a string item.
      // See x:c/@vm (CT_Cell, 18.3.1.4).
      if (
        !cell ||
        position?.formula !== undefined ||
        attr(cell, 'vm') !== undefined ||
        valueOpaque(state, cell)
      )
        return undefined;
      const item = cellStringItem(state.pkg, state.book, cell);
      return item && pronunciation(item, counter);
    },
  };
}

const maxUnits = 32_767;

// x:t (ST_Xstring, 18.4.12 and 22.9.2.19) has simple content. Decode
// after joining split text nodes and before checking the base offsets.
function textOf(el: Element, counter: RunCounter) {
  let raw = '';
  for (const node of el.children) {
    counter.step();
    if (node.type !== 'text') return undefined;
    counter.step(node.value.length);
    if (raw.length + node.value.length > 7 * maxUnits) return undefined;
    raw += node.value;
  }
  return decodeXstring(raw);
}

function runText(run: Element, counter: RunCounter) {
  let text: string | undefined;
  let styled = false;
  for (const node of run.children) {
    counter.step();
    if (node.type !== 'element') {
      if (node.type !== 'text') return undefined;
      counter.step(node.value.length);
      if (node.value.trim()) return undefined;
      continue;
    }
    if (node.ns !== NS.x || text !== undefined) return undefined;
    if (node.local === 'rPr' && run.local === 'r' && !styled) {
      styled = true;
      continue;
    }
    if (node.local !== 't') return undefined;
    text = textOf(node, counter);
    if (text === undefined) return undefined;
  }
  return text;
}

// x:rPh/@sb and @eb (CT_PhoneticRun, 18.4.6) are zero-based offsets.
// For now require contiguous annotations over the entire base. Refuse
// mixed offset conventions, gaps and overlaps. Never invent a reading.
function pronunciation(item: Element, counter: RunCounter) {
  let plain = false,
    rich = false,
    properties = false;
  let base = 0,
    end = 0;
  let result = '';
  for (const node of item.children) {
    counter.step();
    if (node.type !== 'element') {
      if (node.type !== 'text') return undefined;
      counter.step(node.value.length);
      if (node.value.trim()) return undefined;
      continue;
    }
    if (node.ns !== NS.x || properties) return undefined;
    if (node.local === 'phoneticPr') {
      properties = true;
      continue;
    }
    if (node.local === 'rPh') {
      const first = attr(node, 'sb'),
        last = attr(node, 'eb');
      if (
        !first ||
        !last ||
        first.length > 10 ||
        last.length > 10 ||
        !/^\d+$/.test(first) ||
        !/^\d+$/.test(last) ||
        Number(first) !== end ||
        Number(last) <= end ||
        Number(last) > base
      )
        return undefined;
      end = Number(last);
      const hint = runText(node, counter);
      if (!hint || result.length + hint.length > maxUnits) return undefined;
      counter.text(hint.length);
      result += hint;
      continue;
    }
    // x:r (CT_RElt, 18.4.4) contains one x:t after optional x:rPr
    // (CT_RPrElt, 18.4.7). Offsets refer to the combined base text.
    if (end || plain || (node.local !== 'r' && node.local !== 't') || (rich && node.local === 't'))
      return undefined;
    plain = node.local === 't';
    rich = !plain;
    const text = plain ? textOf(node, counter) : runText(node, counter);
    if (text === undefined || base + text.length > maxUnits || /[\uD800-\uDFFF]/.test(text))
      return undefined;
    base += text.length;
  }
  return end && end === base ? result : undefined;
}

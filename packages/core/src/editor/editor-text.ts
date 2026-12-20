// The translator of each editor, for the engine's own callers outside the facade, such as the
// file session's name of the first sheet of a blank workbook. A registry, so that the public
// instance gets no member for it.

import type { EditorTranslate } from './cell-input.ts';
import { englishText } from './english.ts';

const translators = new WeakMap<object, EditorTranslate>();

/** Keep `t` as the translator of `editor`. @internal */
export function registerEditorText(editor: object, t: EditorTranslate): void {
  translators.set(editor, t);
}

/** The translator of `editor`: the English catalog when the engine did not make it. @internal */
export function editorTextOf(editor: object): EditorTranslate {
  return translators.get(editor) ?? englishText;
}

/*!
 * Mokrew
 * Copyright (c) 2026 Chen Jiandong
 * SPDX-License-Identifier: LicenseRef-Mokrew-1.0
 *
 * Licensed under the Mokrew License 1.0.
 * Free for personal, non-commercial use. Commercial use requires prior authorization.
 * Third-party materials retain their own terms.
 * https://github.com/isJDongYa/mokrew/blob/main/LICENSE
 */
import type { editor as Monaco } from 'monaco-editor';
import { textEncodings, type TextEncoding } from '@mokrew/contracts/file-encodings';
import { finite, flag, isObject, list, nullable, optional, reader, shape, text } from '@mokrew/contracts/response-checks';

export interface EditorState {
  original: string;
  text: string;
  version?: string;
  encoding?: TextEncoding;
  encodingOverride?: TextEncoding;
  view?: Monaco.ICodeEditorViewState | null;
  selection?: { start: number; end: number };
  preview?: boolean;
  previewScroll?: number;
  wrap?: boolean;
  csvAligned?: boolean;
}

type SavedEditor = Omit<EditorState, 'original' | 'text'> & {
  draft?: { base: string; start: number; end: number; replacement: string };
};

const encoding = (value: unknown): value is TextEncoding => text(value) && Object.hasOwn(textEncodings, value);
const position = shape({ lineNumber: finite, column: finite });
const readEditor = reader(shape<SavedEditor>({
  version: optional(text), encoding: optional(encoding), encodingOverride: optional(encoding),
  view: optional(nullable(shape({
    cursorState: list(shape({ inSelectionMode: flag, selectionStart: position, position })),
    viewState: shape({ scrollLeft: finite, firstPosition: position, firstPositionDeltaTop: finite }),
    contributionsState: isObject,
  }))),
  selection: optional(shape({ start: finite, end: finite })),
  preview: optional(flag), previewScroll: optional(finite), wrap: optional(flag), csvAligned: optional(flag),
  draft: optional(shape({ base: text, start: finite, end: finite, replacement: text })),
}), 'editor state');

export function restoreEditorState(value: unknown): EditorState {
  const { draft, ...view } = readEditor(value);
  if (!draft) return { ...view, original: '', text: '' };
  const { base, start, end, replacement } = draft;
  if (!Number.isSafeInteger(start) || !Number.isSafeInteger(end) || start < 0 || start > end || end > base.length) {
    throw new TypeError('Invalid editor draft range');
  }
  return { ...view, original: base, text: base.slice(0, start) + replacement + base.slice(end) };
}

export function editorStateForStorage({ original, text, ...view }: EditorState): SavedEditor {
  if (original === text) return view;
  let start = 0;
  const length = Math.min(original.length, text.length);
  while (start < length && original[start] === text[start]) start += 1;
  let end = original.length;
  let changedEnd = text.length;
  while (end > start && changedEnd > start && original[end - 1] === text[changedEnd - 1]) {
    end -= 1;
    changedEnd -= 1;
  }
  return { ...view, draft: { base: original, start, end, replacement: text.slice(start, changedEnd) } };
}

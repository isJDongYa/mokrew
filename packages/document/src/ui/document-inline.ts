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
import { itemAt } from '@mokrew/contracts/field-values';
import { element } from '@mokrew/workbench/ui/elements';

type Run = { text: string };
type ProjectedRun = { text?: unknown };
const runText = (run: ProjectedRun) => typeof run.text === 'string' ? run.text : '';

function characterBoundary(text: string, offset: number): boolean {
  const left = text.charCodeAt(offset - 1);
  const right = text.charCodeAt(offset);
  return !(left >= 0xd800 && left <= 0xdbff && right >= 0xdc00 && right <= 0xdfff);
}

export function textReplacement(original: string, value: string, target?: { start: number; end: number }): { start: number; end: number; text: string } {
  // A content diff alone cannot distinguish identical text in different runs.
  // Accept a captured target only when its surroundings still match.
  if (target) {
    const { start, end } = target;
    const next = end + value.length - original.length;
    if (Number.isInteger(start) && Number.isInteger(end) && start >= 0 && start <= end && end <= original.length && next >= start &&
        characterBoundary(original, start) && characterBoundary(original, end) &&
        characterBoundary(value, start) && characterBoundary(value, next) &&
        value.startsWith(original.slice(0, start)) && value.endsWith(original.slice(end))) {
      return { start, end, text: value.slice(start, next) };
    }
  }
  const before = Array.from(original);
  const after = Array.from(value);
  let left = 0;
  let right = 0;
  while (left < before.length && left < after.length && before[left] === after[left]) left++;
  while (right < before.length - left && right < after.length - left
    && before[before.length - 1 - right] === after[after.length - 1 - right]) right++;
  const start = before.slice(0, left).join('').length;
  const end = original.length - before.slice(before.length - right).join('').length;
  const insertion = after.slice(left, after.length - right).join('');
  return { start, end, text: insertion };
}

export function replaceRunText(runs: ProjectedRun[], value: string): Run[] {
  const original = runs.map(runText).join('');
  if (!runs.length) return [{ text: value }];
  if (original === value) {
    if (runs.every((run): run is Run => typeof run.text === 'string')) return runs;
    return runs.map(run => ({ ...run, text: runText(run) }));
  }
  const { start, end, text: insertion } = textReplacement(original, value);
  const prefix: Run[] = [];
  const suffix: Run[] = [];
  let style = itemAt(runs, 0);
  let cursor = 0;
  for (const run of runs) {
    const text = runText(run);
    if (cursor < start || cursor === 0) style = run;
    if (cursor < start) prefix.push({ ...run, text: text.slice(0, start - cursor) });
    if (cursor + text.length > end) suffix.push({ ...run, text: text.slice(Math.max(0, end - cursor)) });
    cursor += text.length;
  }
  const result = [...prefix, ...(insertion ? [{ ...style, text: insertion }] : []), ...suffix];
  return result.length ? result : [{ ...style, text: '' }];
}

export function inlineText(target: HTMLElement, label: string, value: string, commit: (value: string) => void,
  initial?: { start: number; end: number; insert?: string },
  options?: { textBox?: HTMLElement; readOnly?: boolean; select?: (start: number, end: number) => void; close?: (cancelled: boolean) => void; beforeInput?: (start: number, end: number) => void; input?: (event: InputEvent, editor: HTMLTextAreaElement) => void; key?: (event: KeyboardEvent, editor: HTMLTextAreaElement, cancel: () => void) => boolean }): HTMLTextAreaElement | undefined {
  if (target.querySelector('.document-inline-input')) return;
  const box = options?.textBox ?? target;
  const old = [...box.childNodes];
  const editor = element('textarea', 'document-inline-input');
  editor.rows = Math.min(8, Math.max(1, value.split('\n').length));
  editor.value = initial?.insert === undefined ? value : value.slice(0, initial.start) + initial.insert + value.slice(initial.end);
  editor.setAttribute('aria-label', label);
  editor.readOnly = options?.readOnly === true;
  if (!options?.textBox) editor.style.minHeight = Math.max(22, target.clientHeight) + 'px';
  let finished = false;
  let composing = false;
  box.replaceChildren(editor);
  editor.focus({ preventScroll: true });
  const position = initial ? initial.start + (initial.insert?.length ?? 0) : value.length;
  editor.setSelectionRange(position, initial?.insert === undefined ? initial?.end ?? position : position);
  let previousStart = -1, previousEnd = -1;
  const selection = () => {
    if (finished || previousStart === editor.selectionStart && previousEnd === editor.selectionEnd) return;
    previousStart = editor.selectionStart;
    previousEnd = editor.selectionEnd;
    options?.select?.(previousStart, previousEnd);
  };
  if (options?.input) editor.addEventListener('input', event => {
    if (!finished && !editor.readOnly && !composing && event instanceof InputEvent && !event.isComposing) options.input?.(event, editor);
  });
  if (options?.select) {
    selection();
    for (const event of ['select', 'pointerup', 'keyup', 'input']) editor.addEventListener(event, selection);
  }
  function finish(cancelled = false): void {
    if (finished) return;
    if (!cancelled) selection();
    finished = true;
    box.replaceChildren(...old);
    if (!cancelled && !editor.readOnly && editor.value !== value && target.isConnected) commit(editor.value);
    options?.close?.(cancelled);
  }
  if (options?.beforeInput) editor.addEventListener('beforeinput', () => {
    if (!finished && !editor.readOnly) options.beforeInput?.(editor.selectionStart,editor.selectionEnd);
  });
  editor.addEventListener('compositionstart', () => { composing = true });
  editor.addEventListener('compositionend', () => { composing = false });
  editor.addEventListener('keydown', event => {
    if (event.isComposing || composing) return;
    if (options?.key?.(event, editor, () => finish(true))) { event.preventDefault(); event.stopPropagation(); return }
    if (event.key !== 'Escape' && (event.key !== 'Enter' || event.shiftKey)) return;
    event.preventDefault();
    event.stopPropagation();
    finish(event.key === 'Escape');
    target.focus({ preventScroll: true });
  });
  editor.addEventListener('blur', () => finish(), { once: true });
  return editor;
}

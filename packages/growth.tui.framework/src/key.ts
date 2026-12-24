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
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import { segmentGraphemes } from './width.js';

export type KeyModifier = 'ctrl' | 'alt' | 'meta' | 'shift';
export type KeyPhase = 'press' | 'repeat' | 'release';

export type KeyEvent =
  | {
      kind: 'key';
      name: string;
      text?: string;
      ctrl?: true;
      alt?: true;
      meta?: true;
      shift?: true;
      modifier?: KeyModifier;
      phase?: KeyPhase;
    }
  | {
      kind: 'paste';
      text: string;
    };

export interface KeyParseResult {
  events: KeyEvent[];
  pending: string;
}

export interface KeyParseInspection {
  event: KeyEvent;
  raw: string;
}

export interface KeyInspectedParseResult extends KeyParseResult {
  inspections: KeyParseInspection[];
}

const ESC = '\x1b';
const PASTE_START = '\x1b[200~';
const PASTE_END = '\x1b[201~';

const csiMap: Record<string, string> = {
  A: 'up',
  B: 'down',
  C: 'right',
  D: 'left',
  H: 'home',
  F: 'end',
  '1~': 'home',
  '11~': 'f1',
  '12~': 'f2',
  '13~': 'f3',
  '14~': 'f4',
  '15~': 'f5',
  '17~': 'f6',
  '18~': 'f7',
  '19~': 'f8',
  '20~': 'f9',
  '21~': 'f10',
  '23~': 'f11',
  '24~': 'f12',
  '3~': 'delete',
  '4~': 'end',
  '5~': 'pageup',
  '6~': 'pagedown',
};

const modifiedCsiFinalMap: Record<string, string> = {
  A: 'up',
  B: 'down',
  C: 'right',
  D: 'left',
  H: 'home',
  F: 'end',
  P: 'f1',
  Q: 'f2',
  R: 'f3',
  S: 'f4',
};

const ss3Map: Record<string, string> = {
  A: 'up',
  B: 'down',
  C: 'right',
  D: 'left',
  H: 'home',
  F: 'end',
  P: 'f1',
  Q: 'f2',
  R: 'f3',
  S: 'f4',
  M: 'enter',
  j: '*',
  k: '+',
  l: ',',
  m: '-',
  n: '.',
  p: '0',
  q: '1',
  r: '2',
  s: '3',
  t: '4',
  u: '5',
  v: '6',
  w: '7',
  x: '8',
  y: '9',
};

const shiftedPrintableMap: Record<string, string> = {
  '`': '~',
  '1': '!',
  '2': '@',
  '3': '#',
  '4': '$',
  '5': '%',
  '6': '^',
  '7': '&',
  '8': '*',
  '9': '(',
  '0': ')',
  '-': '_',
  '=': '+',
  '[': '{',
  ']': '}',
  '\\': '|',
  ';': ':',
  "'": '"',
  ',': '<',
  '.': '>',
  '/': '?',
};

const keypadPagingKeys: Record<number, string> = {
  57412: '-',
  57413: '+',
  57421: 'pageup',
  57422: 'pagedown',
};

export class KeyParser {
  private pending = '';

  feed(input: string): KeyParseResult {
    const { events, pending } = this.feedInspected(input);
    return { events, pending };
  }

  feedInspected(input: string): KeyInspectedParseResult {
    const events: KeyEvent[] = [];
    const inspections: KeyParseInspection[] = [];
    const data = this.pending + input;
    this.pending = '';

    let index = 0;
    while (index < data.length) {
      if (data.startsWith(PASTE_START, index)) {
        const pasteEnd = data.indexOf(PASTE_END, index + PASTE_START.length);
        if (pasteEnd === -1) {
          this.pending = data.slice(index);
          break;
        }
        const event: KeyEvent = {
          kind: 'paste',
          text: data.slice(index + PASTE_START.length, pasteEnd),
        };
        const nextIndex = pasteEnd + PASTE_END.length;
        events.push(event);
        inspections.push({ event, raw: data.slice(index, nextIndex) });
        index = nextIndex;
        continue;
      }

      const char = itemAt(data, index);
      if (char === ESC) {
        const parsed = this.parseEscape(data, index);
        if (parsed === 'pending') {
          this.pending = data.slice(index);
          break;
        }
        events.push(parsed.event);
        inspections.push({ event: parsed.event, raw: data.slice(index, parsed.nextIndex) });
        index = parsed.nextIndex;
        continue;
      }

      const parsedControl = parseControl(char);
      if (parsedControl) {
        events.push(parsedControl);
        inspections.push({ event: parsedControl, raw: char ?? '' });
        index += 1;
        continue;
      }

      const grapheme = segmentGraphemes(data.slice(index))[0] ?? char;
      const event = key(grapheme, { text: grapheme });
      events.push(event);
      inspections.push({ event, raw: grapheme });
      index += grapheme.length;
    }

    return { events, pending: this.pending, inspections };
  }

  hasPendingEscape(): boolean { return this.pending === ESC }

  flushPending(): KeyParseResult {
    if (!this.pending) {
      return { events: [], pending: '' };
    }

    const pending = this.pending;
    this.pending = '';
    if (pending === ESC) {
      return {
        events: [key('escape')],
        pending: '',
      };
    }

    return { events: [], pending: '' };
  }

  private parseEscape(data: string, index: number): { event: KeyEvent; nextIndex: number } | 'pending' {
    if (index + 1 >= data.length) return 'pending';
    const next = itemAt(data, index + 1);

    if (next === '[') {
      const finalIndex = findCsiFinal(data, index + 2);
      if (finalIndex === -1) return 'pending';
      const payload = data.slice(index + 2, finalIndex + 1);
      const modified = parseModifiedCsi(payload);
      if (modified) {
        return {
          event: modified,
          nextIndex: finalIndex + 1,
        };
      }
      return {
        event: key(csiMap[payload] ?? payload),
        nextIndex: finalIndex + 1,
      };
    }

    if (next === 'O') {
      if (index + 2 >= data.length) return 'pending';
      const name = ss3Map[itemAt(data, index + 2)] ?? itemAt(data, index + 2);
      return {
        event: keyFromName(name),
        nextIndex: index + 3,
      };
    }

    if (next === '\r' || next === '\n') return { event: key('enter', { alt: true }), nextIndex: index + 2 };
    const altText = segmentGraphemes(data.slice(index + 1))[0] ?? next;
    return {
      event: key(altText, { alt: true, text: altText }),
      nextIndex: index + 1 + altText.length,
    };
  }
}

function parseControl(char: string | undefined): KeyEvent | null {
  if (char === undefined) return null;
  if (char === '\r' || char === '\n') return key('enter');
  if (char === '\t') return key('tab');
  if (char === '\x7f' || char === '\b') return key('backspace');
  if (char === '\x00') return key('2', { ctrl: true, text: '2' });
  if (char === '\x1c') return key('4', { ctrl: true, text: '4' });
  if (char === '\x1d') return key('5', { ctrl: true, text: '5' });
  if (char === '\x1e') return key('6', { ctrl: true, text: '6' });
  if (char === '\x1f') return key('7', { ctrl: true, text: '7' });

  const codePoint = char.codePointAt(0);
  if (codePoint !== undefined && codePoint >= 1 && codePoint <= 26) {
    return key(String.fromCharCode(96 + codePoint), { ctrl: true });
  }

  return null;
}

function parseModifiedCsi(payload: string): KeyEvent | null {
  const final = payload.at(-1);
  if (!final) return null;
  if (payload === 'Z') {
    return key('tab', { shift: true });
  }
  const rawParams = payload.slice(0, -1).split(';');
  const params = rawParams.map((value) => Number.parseInt(value.split(':')[0] ?? value, 10));

  if (final === 'u' && params.length >= 3 && params[0] === 27 && Number.isFinite(params[1]) && Number.isFinite(params[2])) {
    const modifierParam = parseKittyModifierParam(rawParams[1]);
    return keyFromCodepoint(itemAt(params, 2), modifierParam.modifierCode, modifierParam.phase);
  }

  if (final === 'u' && params.length >= 1 && Number.isFinite(params[0])) {
    const modifierParam = parseKittyModifierParam(rawParams[1]);
    return keyFromCodepoint(itemAt(params, 0), modifierParam.modifierCode, modifierParam.phase);
  }

  if (final === '~' && params.length >= 3 && params[0] === 27 && Number.isFinite(params[1]) && Number.isFinite(params[2])) {
    const modifierParam = parseKittyModifierParam(rawParams[1]);
    return keyFromCodepoint(itemAt(params, 2), modifierParam.modifierCode, modifierParam.phase);
  }

  const modifiedName = final === '~' ? csiMap[`${params[0]}~`] : modifiedCsiFinalMap[final];
  if (modifiedName && params.length >= 2 && Number.isFinite(params[1])) {
    const modifierParam = parseKittyModifierParam(rawParams[1]);
    return key(modifiedName, {
      ...modifiersFromCode(modifierParam.modifierCode),
      ...(modifierParam.phase ? { phase: modifierParam.phase } : {}),
    });
  }

  return null;
}

function keyFromCodepoint(codePoint: number, modifierCode: number, phase?: KeyPhase): KeyEvent | null {
  const modifierName = modifierNameFromCodepoint(codePoint);
  if (modifierName) {
    const modifiers = modifiersFromCode(modifierCode);
    return key(modifierName, {
      ...modifiers,
      ...(phase !== 'release' && modifierName === 'ctrl' ? { ctrl: true as const } : {}),
      ...(phase !== 'release' && modifierName === 'alt' ? { alt: true as const } : {}),
      ...(phase !== 'release' && modifierName === 'meta' ? { meta: true as const } : {}),
      ...(phase !== 'release' && modifierName === 'shift' ? { shift: true as const } : {}),
      modifier: modifierName,
      ...(phase ? { phase } : {}),
    });
  }

  const keypad = keypadPagingKeys[codePoint];
  if (keypad) return key(keypad, { ...modifiersFromCode(modifierCode), ...((keypad.length === 1) && { text: keypad }), ...(phase !== undefined && { phase }) });

  let name = keyNameFromCodepoint(codePoint);
  if (!name) return null;
  const modifiers = modifiersFromCode(modifierCode);
  let text = codePoint >= 0x20 && codePoint !== 0x7f ? String.fromCodePoint(codePoint) : undefined;
  if (text && modifiers.shift && !modifiers.ctrl && !modifiers.alt) {
    const shifted = shiftedPrintableMap[text] ?? shiftedLetter(text);
    if (shifted) {
      name = shifted;
      text = shifted;
    }
  }
  return key(name, {
    ...modifiers,
    ...(text ? { text } : {}),
    ...(phase ? { phase } : {}),
  });
}

function parseKittyModifierParam(value: string | undefined): { modifierCode: number; phase?: KeyPhase } {
  if (!value) return { modifierCode: 1 };
  const parts = value.split(':');
  const modifierCode = Number.parseInt(parts[0] ?? '', 10);
  return {
    modifierCode: Number.isFinite(modifierCode) ? modifierCode : 1,
    ...optionalField('phase', keyPhaseFromCode(Number.parseInt(parts[1] ?? '', 10))),
  };
}

function keyPhaseFromCode(value: number): KeyPhase | undefined {
  if (value === 1) return 'press';
  if (value === 2) return 'repeat';
  if (value === 3) return 'release';
  return undefined;
}

function modifierNameFromCodepoint(codePoint: number): KeyModifier | null {
  switch (codePoint) {
    case 57441:
    case 57447:
      return 'shift';
    case 57442:
    case 57448:
      return 'ctrl';
    case 57443:
    case 57449:
      return 'alt';
    case 57444:
    case 57450:
      return 'meta';
    default:
      return null;
  }
}

function keyNameFromCodepoint(codePoint: number): string | null {
  if (codePoint === 9) return 'tab';
  if (codePoint === 13) return 'enter';
  if (codePoint === 27) return 'escape';
  if (codePoint === 127) return 'backspace';
  if (codePoint >= 0x20) return String.fromCodePoint(codePoint);
  return null;
}

function modifiersFromCode(value: number): { ctrl?: true; alt?: true; meta?: true; shift?: true } {
  const mask = Math.max(0, Math.floor(value) - 1);
  return {
    ...(mask & 0b001 ? { shift: true as const } : {}),
    ...(mask & 0b010 ? { alt: true as const } : {}),
    ...(mask & 0b100 ? { ctrl: true as const } : {}),
    ...(mask & 0b1000 ? { meta: true as const } : {}),
  };
}

function findCsiFinal(data: string, start: number): number {
  for (let index = start; index < data.length; index += 1) {
    const codePoint = data.codePointAt(index);
    if (codePoint === undefined) return -1;
    if (codePoint >= 0x40 && codePoint <= 0x7e) {
      return index;
    }
  }
  return -1;
}

function key(
  name: string,
  options: { text?: string; ctrl?: true; alt?: true; meta?: true; shift?: true; modifier?: KeyModifier; phase?: KeyPhase } = {},
): KeyEvent {
  return {
    kind: 'key',
    name,
    ...(options.text !== undefined ? { text: options.text } : {}),
    ...(options.ctrl ? { ctrl: true as const } : {}),
    ...(options.alt ? { alt: true as const } : {}),
    ...(options.meta ? { meta: true as const } : {}),
    ...(options.shift ? { shift: true as const } : {}),
    ...(options.modifier ? { modifier: options.modifier } : {}),
    ...(options.phase ? { phase: options.phase } : {}),
  };
}

function keyFromName(name: string): KeyEvent {
  return name.length === 1 && name.charCodeAt(0) >= 0x20
    ? key(name, { text: name })
    : key(name);
}

function shiftedLetter(value: string): string | null {
  return /^[a-z]$/u.test(value) ? value.toUpperCase() : null;
}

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
import { parseWordFieldInstruction, wordFieldSwitchName, wordFieldTokens } from '@mokrew/docx-shared/field-syntax';

type PrintOperand =
  | { kind: 'printer-control'; value: string }
  | { kind: 'postscript'; rectangle: string; value: string };

export type WordFieldDirective =
  | { kind: 'private' }
  | { kind: 'print'; rawInstruction: string; operands?: PrintOperand[] }
  | { kind: 'advance'; horizontal: number; vertical: number; absoluteX?: number; absoluteY?: number };

const advanceSwitches = ['d', 'u', 'l', 'r', 'x', 'y'];

function readWordPrintOperands(instruction: string): PrintOperand[] | undefined {
  const tokens = wordFieldTokens(instruction);
  if (!tokens) return undefined;
  const operands: PrintOperand[] = [];
  for (let index = 1; index < tokens.length; index++) {
    const token = itemAt(tokens, index);
    const name = wordFieldSwitchName(token);
    if (!name) {
      operands.push({ kind: 'printer-control', value: token.value });
      continue;
    }
    if (name !== 'p') return undefined;
    const [rectangle, payload] = tokens.slice(index + 1, index + 3);
    if (!rectangle || !payload || wordFieldSwitchName(rectangle) || wordFieldSwitchName(payload)) return undefined;
    operands.push({ kind: 'postscript', rectangle: rectangle.value, value: payload.value });
    index += 2;
  }
  return operands;
}

export function readWordFieldDirective(instruction: string, containsFields = false): WordFieldDirective | undefined {
  const command = instruction.trim().split(/\s/u, 1)[0]?.toUpperCase();
  if (command === 'PRIVATE') return { kind: 'private' };
  if (command === 'PRINT') {
    const operands = containsFields ? undefined : readWordPrintOperands(instruction);
    return { kind: 'print', rawInstruction: instruction, ...(operands ? { operands } : {}) };
  }
  if (command !== 'ADVANCE') return undefined;
  const parsed = parseWordFieldInstruction(instruction, advanceSwitches);
  if (!parsed || parsed.args.length || [...parsed.switches.keys()].some(key => !advanceSwitches.includes(key) && key !== '*')) return undefined;
  const offsets = new Map<string, number>();
  for (const { key, value } of parsed.orderedSwitches) {
    if (key === '*') continue;
    if (typeof value !== 'string' || !/^[+-]?(?:\d+(?:\.\d+)?|\.\d+)$/u.test(value)) return undefined;
    const points = Number(value);
    if (!Number.isFinite(points) || Math.abs(points) > 3168) return undefined;
    offsets.set(key, points);
  }
  return {
    kind: 'advance',
    horizontal: (offsets.get('r') ?? 0) - (offsets.get('l') ?? 0),
    vertical: (offsets.get('d') ?? 0) - (offsets.get('u') ?? 0),
    ...(offsets.has('x') ? { absoluteX: offsets.get('x') } : {}),
    ...(offsets.has('y') ? { absoluteY: offsets.get('y') } : {}),
  };
}

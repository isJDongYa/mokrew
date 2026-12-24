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
import {officeMathLinearSource, replaceOfficeMathLinear} from '@mokrew/document/opc/ooxml/office-math';
import {readUnicodeMath, formatUnicodeMath} from './wordUnicodeMath.js';

export {equivalentOfficeMathLinear as equivalentWordMathLinear, officeMathLinearSource as wordMathLinearSource}
  from '@mokrew/document/opc/ooxml/office-math';

type MathNode = Parameters<typeof replaceOfficeMathLinear>[0];
const part = (parent: MathNode | undefined, name: string): MathNode | undefined =>
  parent?.children.find((child): child is MathNode => child.kind === 'element'
    && child.name.namespaceUri === parent.name.namespaceUri && child.name.localName === name);

// A Word bracket template has explicit dPr. Changing just the delimiters
// should not rebuild its argument or discard run formatting and controls.
export function replaceWordMathLinear(root: MathNode, expected: unknown, edited: unknown): void {
  if (typeof expected === 'string' && typeof edited === 'string' && officeMathLinearSource(root) === expected) {
    const equation = root.name.localName === 'oMathPara' ? part(root, 'oMath') : root;
    const properties = part(part(equation, 'd'), 'dPr');
    const value = (name: string) => part(properties, name)?.attributes.find(a =>
      a.name.namespaceUri === root.name.namespaceUri && a.name.localName === 'val');
    const left = value('begChr'), right = value('endChr');
    if (left && right) {
      const before = readUnicodeMath(expected), after = readUnicodeMath(edited);
      const prior = before[0], next = after[0];
      if (before.length === 1 && after.length === 1 && prior?.kind === 'fence' && next?.kind === 'fence'
        && prior.open === left.value && prior.close === right.value
        && formatUnicodeMath(prior.body) === formatUnicodeMath(next.body)) {
        left.value = next.open;
        right.value = next.close;
        return;
      }
    }
  }
  replaceOfficeMathLinear(root, expected, edited);
}

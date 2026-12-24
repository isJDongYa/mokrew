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
import { numbers, isList } from '@mokrew/contracts/field-values';
import { isPdfDict, isPdfName } from '@mokrew/document/pdf/syntax/pdfValues';

const exactTypes: Readonly<Record<string, string>> = Object.freeze({
    q: '', Q: '', cm: 'nnnnnn', w: 'n', J: 'n', j: 'n', M: 'n', d: 'an', ri: 'N', i: 'n', gs: 'N',
    m: 'nn', l: 'nn', c: 'nnnnnn', v: 'nnnn', y: 'nnnn', h: '', re: 'nnnn',
    S: '', s: '', f: '', F: '', 'f*': '', B: '', 'B*': '', b: '', 'b*': '', n: '', W: '', 'W*': '',
    CS: 'N', cs: 'N', G: 'n', g: 'n', RG: 'nnn', rg: 'nnn', K: 'nnnn', k: 'nnnn',
    BT: '', ET: '', Tc: 'n', Tw: 'n', Tz: 'n', TL: 'n', Tf: 'Nn', Tr: 'n', Ts: 'n',
    Td: 'nn', TD: 'nn', Tm: 'nnnnnn', 'T*': '', Tj: 's', "'": 's', '"': 'nns', TJ: 't',
    d0: 'nn', d1: 'nnnnnn', Do: 'N', sh: 'N', BI: '', MP: 'N', DP: 'Np',
    BMC: 'N', BDC: 'Np', EMC: '', BX: '', EX: '',
});
const colorOperators = new Set(['SC', 'SCN', 'sc', 'scn']);

function numeric(value: unknown): value is number {
    return typeof value === 'number' && Number.isFinite(value);
}

function matchesOperand(type: string, value: unknown): boolean {
    switch (type) {
        case 'n': return numeric(value);
        case 'N': return isPdfName(value);
        case 's': return typeof value === 'string';
        case 'p': return isPdfName(value) || isPdfDict(value);
        case 'a': return isList(value) && value.every(numeric);
        case 't': return isList(value) && value.every(item => typeof item === 'string' || numeric(item));
        default: return false;
    }
}

export function validPdfDashPattern(lengths: readonly number[]) {
    return lengths.length === 0 || (lengths.every(value=>Number.isFinite(value) && value>=0)
        && lengths.some(value=>value>0));
}

function inRange(operator: string, operands: readonly unknown[]) {
    const first = typeof operands[0]==='number' ? operands[0] : NaN;
    switch (operator) {
        case 'w': return first>=0;
        case 'J':
        case 'j': return Number.isInteger(first) && first>=0 && first<=2;
        case 'M': return first>=1;
        case 'd': return numbers(operands[0]) && validPdfDashPattern(operands[0]);
        case 'i': return first>=0 && first<=100;
        case 'Tr': return Number.isInteger(first) && first>=0 && first<=7;
        default: return true;
    }
}

export function pdfContentOperandError(operator: string, operands: readonly unknown[]): 'operand-count' | 'operand-type' | 'operand-range' | undefined {
    const types = exactTypes[operator];
    if (Object.hasOwn(exactTypes, operator) && types) {
        if (operands.length !== types.length) return 'operand-count';
        if (operands.some((value, index) => !matchesOperand(types.charAt(index), value))) return 'operand-type';
        if (!inRange(operator, operands)) return 'operand-range';
    } else if (colorOperators.has(operator)) {
        if (operands.length === 0) return 'operand-count';
        const patternAllowed = operator.endsWith('N') || operator.endsWith('n');
        if (operands.some((value, index) => !numeric(value)
            && !(patternAllowed && index === operands.length - 1 && isPdfName(value)))) return 'operand-type';
    }
    return undefined;
}

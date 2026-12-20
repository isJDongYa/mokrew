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
        case 'a': return Array.isArray(value) && value.every(numeric);
        case 't': return Array.isArray(value) && value.every(item => typeof item === 'string' || numeric(item));
        default: return false;
    }
}

export function pdfContentOperandError(operator: string, operands: readonly unknown[]): 'operand-count' | 'operand-type' | undefined {
    if (Object.hasOwn(exactTypes, operator)) {
        const types = exactTypes[operator]!;
        if (operands.length !== types.length) return 'operand-count';
        if (operands.some((value, index) => !matchesOperand(types[index]!, value))) return 'operand-type';
    } else if (colorOperators.has(operator)) {
        if (operands.length === 0) return 'operand-count';
        const patternAllowed = operator.endsWith('N') || operator.endsWith('n');
        if (operands.some((value, index) => !numeric(value)
            && !(patternAllowed && index === operands.length - 1 && isPdfName(value)))) return 'operand-type';
    }
    return undefined;
}

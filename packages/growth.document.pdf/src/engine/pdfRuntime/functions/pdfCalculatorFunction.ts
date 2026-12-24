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
import { numbers } from '@mokrew/contracts/field-values';
import type { PdfFunctionContext } from '../pdfTypes.js';
import type { PdfDictValue, PdfStreamValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfNumberArray as numberArray } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { clampPdfFunctionOutputs, decodePdfFunctionStream } from './pdfFunctionHelpers.js';

type CalculatorProcedure = (number | string | boolean | CalculatorProcedure)[];
function hasOperator<T extends object>(operations:T, key:string): key is keyof T & string {
    return Object.hasOwn(operations,key);
}

const numericLiteral = /^[+-]?(?:\d+\.?\d*|\.\d+)$/u;
const programs = new WeakMap<PdfStreamValue, CalculatorProcedure | null>();
const degrees = 180 / Math.PI;
const log = (value: number) => Math.log(value);
const unary = {
    abs: Math.abs, ceiling: Math.ceil, floor: Math.floor, round: Math.round, truncate: Math.trunc,
    neg: (value: number) => -value, sqrt: Math.sqrt, ln: log, log: Math.log10,
    cos: (value: number) => Math.cos(value / degrees), sin: (value: number) => Math.sin(value / degrees),
    cvi: Math.trunc, cvr: (value: number) => value,
};
const binary = {
    add: (a: number,b: number) => a+b, sub: (a: number,b: number) => a-b, mul: (a: number,b: number) => a*b, div: (a: number,b: number) => a/b,
    idiv: (a: number,b: number) => Math.trunc(a/b), mod: (a: number,b: number) => a%b, exp: Math.pow,
    atan: (a: number,b: number) => (Math.atan2(a,b)*degrees + 360) % 360,
    ge: (a: number,b: number) => a>=b, gt: (a: number,b: number) => a>b, le: (a: number,b: number) => a<=b, lt: (a: number,b: number) => a<b,
    bitshift: (a: number,b: number) => b>=32 || b<=-32 ? 0 : b<0 ? (a>>>-b)|0 : a<<b,
};
// PDF logical operators accept either two booleans or two integers.
// JavaScript coerces both operands to integers for the bitwise operation.
const bitwise = {
    and: (a: number, b: number) => a & b,
    or: (a: number, b: number) => a | b,
    xor: (a: number, b: number) => a ^ b,
};
function parseProgram(text: string) {
    const tokens = text.replace(/%[^\r\n]*/gu, '').match(/[{}]|[^\s{}]+/gu) ?? [];
    if (tokens.length > 10000 || tokens[0] !== '{' || tokens.at(-1) !== '}') return null;
    const procedures: CalculatorProcedure[] = [[]];
    for (const token of tokens) {
        const body = procedures.at(-1);
        if (!body) return null;
        if (token === '{') {
            if (procedures.length > 32) return null;
            const procedure: CalculatorProcedure = [];
            body.push(procedure);
            procedures.push(procedure);
        }
        else if (token === '}') {
            if (procedures.length === 1) return null;
            procedures.pop();
        }
        else if (numericLiteral.test(token)) {
            const value = Number(token);
            if (!Number.isFinite(value)) return null;
            body.push(value);
        }
        else {
            body.push(token === 'true' ? true : token === 'false' ? false : token);
        }
    }
    const [root] = procedures;
    const procedure = root?.[0];
    return procedures.length===1 && root?.length===1 && Array.isArray(procedure) ? procedure : null;
}
function executeProgram(program: CalculatorProcedure, inputs: number[]) {
    const stack: CalculatorProcedure = [...inputs];
    let remaining = 10000;
    const pop = () => {
        const item = stack.pop();
        if (item===undefined) throw new Error('Calculator stack underflow');
        return item;
    };
    const number = () => {
        const value = pop();
        if (typeof value !== 'number') throw new Error('Expected a calculator number');
        return value;
    };
    const integer = () => {
        const value = number();
        if (!Number.isInteger(value)) throw new Error('Expected a calculator integer');
        return value;
    };
    const peek = (index: number) => {
        const item = stack[stack.length - 1 - index];
        if (item === undefined || index < 0) throw new Error('Invalid calculator stack index');
        return item;
    };
    const popProcedure = () => {
        const code = pop();
        if (!Array.isArray(code)) throw new Error('Expected a calculator procedure');
        return code;
    };
    const run = (procedure: CalculatorProcedure) => {
        for (const token of procedure) {
            if (--remaining < 0 || stack.length > 512) throw new Error('Calculator execution limit');
            if (typeof token !== 'string') {
                stack.push(token);
                continue;
            }
            if (hasOperator(unary, token)) {
                stack.push(unary[token](number()));
                continue;
            }
            if (hasOperator(binary, token)) {
                const right = number();
                stack.push(binary[token](number(),right));
                continue;
            }
            if (hasOperator(bitwise, token)) {
                const right = pop();
                const left = pop();
                if (typeof left === 'boolean' && typeof right === 'boolean') stack.push(Boolean(bitwise[token](Number(left),Number(right))));
                else if (typeof left==='number' && typeof right==='number' && Number.isInteger(left) && Number.isInteger(right)) stack.push(bitwise[token](left,right));
                else throw new Error('Invalid calculator logical operands');
                continue;
            }
            switch (token) {
                case 'eq': stack.push(pop() === pop()); break;
                case 'ne': stack.push(pop() !== pop()); break;
                case 'not': {
                    const item = pop();
                    if (typeof item === 'boolean') stack.push(!item);
                    else if (typeof item==='number' && Number.isInteger(item)) stack.push(~(item));
                    else throw new Error('Invalid calculator logical operand');
                    break;
                }
                case 'dup': stack.push(peek(0)); break;
                case 'exch': {
                    const right = pop();
                    const left = pop();
                    stack.push(right,left);
                    break;
                }
                case 'pop': pop(); break;
                case 'copy': {
                    const count = integer();
                    if (count < 0 || count > stack.length) throw new Error('Invalid calculator copy count');
                    if (count > 0) stack.push(...stack.slice(-count));
                    break;
                }
                case 'index': stack.push(peek(integer())); break;
                case 'roll': {
                    const shift = integer();
                    const count = integer();
                    if (count < 0 || count > stack.length) throw new Error('Invalid calculator roll count');
                    if (count < 2) break;
                    const values = stack.splice(-count);
                    const offset = (count - shift % count) % count;
                    stack.push(...values.slice(offset), ...values.slice(0,offset));
                    break;
                }
                case 'if':
                case 'ifelse': {
                    const alternative = popProcedure();
                    const truth = token === 'ifelse' ? popProcedure() : alternative;
                    const condition = pop();
                    if (typeof condition !== 'boolean') throw new Error('Invalid calculator condition');
                    if (condition) run(truth);
                    else if (token === 'ifelse') run(alternative);
                    break;
                }
                default: throw new Error('Unsupported calculator operator');
            }
        }
    };
    try {
        run(program);
        return stack;
    }
    catch {
        return null;
    }
}
export function evaluateCalculatorPdfFunction(context: PdfFunctionContext, stream: PdfStreamValue, dict: PdfDictValue, inputs: number[]) {
    const range = numberArray(dict.entries.Range);
    if (!range?.length || range.length % 2 !== 0) return null;
    let program = programs.get(stream);
    if (program === undefined) {
        program = parseProgram(decodePdfFunctionStream(context, stream).toString('latin1'));
        programs.set(stream, program);
    }
    if (!program) return null;
    const results = executeProgram(program, inputs)?.slice(-range.length/2);
    return results?.length === range.length / 2 && numbers(results) ? clampPdfFunctionOutputs(results, range) : null;
}

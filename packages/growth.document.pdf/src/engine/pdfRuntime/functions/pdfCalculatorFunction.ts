// @ts-nocheck
import { pdfNumberArray as numberArray } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { clampPdfFunctionOutputs, decodePdfFunctionStream } from './pdfFunctionHelpers.js';

const numericLiteral = /^[+-]?(?:\d+\.?\d*|\.\d+)$/u;
const programs = new WeakMap();
const degrees = 180 / Math.PI;
const log = value => Math.log(value);
const unary = {
    abs: Math.abs, ceiling: Math.ceil, floor: Math.floor, round: Math.round, truncate: Math.trunc,
    neg: value => -value, sqrt: Math.sqrt, ln: log, log: Math.log10,
    cos: value => Math.cos(value / degrees), sin: value => Math.sin(value / degrees),
    cvi: Math.trunc, cvr: value => value,
};
const binary = {
    add: (a,b) => a+b, sub: (a,b) => a-b, mul: (a,b) => a*b, div: (a,b) => a/b,
    idiv: (a,b) => Math.trunc(a/b), mod: (a,b) => a%b, exp: Math.pow,
    atan: (a,b) => (Math.atan2(a,b)*degrees + 360) % 360,
    ge: (a,b) => a>=b, gt: (a,b) => a>b, le: (a,b) => a<=b, lt: (a,b) => a<b,
    bitshift: (a,b) => b>=32 || b<=-32 ? 0 : b<0 ? (a>>>-b)|0 : a<<b,
};
const bitwise = {
    and: (a,b) => a&b, or: (a,b) => a|b, xor: (a,b) => a^b,
};
function parseProgram(text) {
    const tokens = text.replace(/%[^\r\n]*/gu, '').match(/[{}]|[^\s{}]+/gu) ?? [];
    if (tokens.length > 10000 || tokens[0] !== '{' || tokens.at(-1) !== '}') return null;
    const procedures = [[]];
    for (const token of tokens) {
        const body = procedures.at(-1);
        if (token === '{') {
            if (procedures.length > 32) return null;
            const procedure = [];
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
    return procedures.length===1 && procedures[0].length===1 ? procedures[0][0] : null;
}
function executeProgram(program, inputs) {
    const stack = [...inputs];
    let remaining = 10000;
    const pop = () => {
        if (stack.length === 0) throw new Error('Calculator stack underflow');
        return stack.pop();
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
    const peek = index => {
        const item = stack[stack.length - 1 - index];
        if (item === undefined || index < 0) throw new Error('Invalid calculator stack index');
        return item;
    };
    const popProcedure = () => {
        const code = pop();
        if (!Array.isArray(code)) throw new Error('Expected a calculator procedure');
        return code;
    };
    const run = procedure => {
        for (const token of procedure) {
            if (--remaining < 0 || stack.length > 512) throw new Error('Calculator execution limit');
            if (typeof token !== 'string') {
                stack.push(token);
                continue;
            }
            if (Object.hasOwn(unary, token)) {
                stack.push(unary[token](number()));
                continue;
            }
            if (Object.hasOwn(binary, token)) {
                const right = number();
                stack.push(binary[token](number(),right));
                continue;
            }
            if (Object.hasOwn(bitwise, token)) {
                const right = pop();
                const left = pop();
                if (typeof left === 'boolean' && typeof right === 'boolean') stack.push(Boolean(bitwise[token](left,right)));
                else if (Number.isInteger(left) && Number.isInteger(right)) stack.push(bitwise[token](left,right));
                else throw new Error('Invalid calculator logical operands');
                continue;
            }
            switch (token) {
                case 'eq': stack.push(pop() === pop()); break;
                case 'ne': stack.push(pop() !== pop()); break;
                case 'not': {
                    const item = pop();
                    if (typeof item === 'boolean') stack.push(!item);
                    else if (Number.isInteger(item)) stack.push(~item);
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
export function evaluateCalculatorPdfFunction(context, stream, dict, inputs) {
    const range = numberArray(dict.entries.Range);
    if (!range?.length || range.length % 2 !== 0) return null;
    let program = programs.get(stream);
    if (program === undefined) {
        program = parseProgram(decodePdfFunctionStream(context, stream).toString('latin1'));
        programs.set(stream, program);
    }
    if (!program) return null;
    const results = executeProgram(program, inputs)?.slice(-range.length/2);
    return results?.length === range.length / 2 && results.every(Number.isFinite) ? clampPdfFunctionOutputs(results, range) : null;
}

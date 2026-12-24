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
import type { ParsedPdfCffFont, PdfCffPathCommand } from '../pdfTypes.js';
function subrBias(count: number): number {
    if (count < 1240)
        return 107;
    if (count < 33900)
        return 1131;
    return 32768;
}
function readType2Number(data: Buffer, offset: number): { value: number; offset: number } | null {
    const byte = data[offset] ?? 0;
    if (byte === 28 && offset + 2 < data.length) {
        return { value: data.readInt16BE(offset + 1), offset: offset + 3 };
    }
    if (byte === 255 && offset + 4 < data.length) {
        return { value: data.readInt32BE(offset + 1) / 65536, offset: offset + 5 };
    }
    if (byte >= 32 && byte <= 246) {
        return { value: byte - 139, offset: offset + 1 };
    }
    if (byte >= 247 && byte <= 250) {
        return { value: (byte - 247) * 256 + (data[offset + 1] ?? 0) + 108, offset: offset + 2 };
    }
    if (byte >= 251 && byte <= 254) {
        return { value: -(byte - 251) * 256 - (data[offset + 1] ?? 0) - 108, offset: offset + 2 };
    }
    return null;
}
export function appendPdfCffGlyphPath(parsed: ParsedPdfCffFont, glyphIndex: number): PdfCffPathCommand[] | null {
    const charString = parsed.charStrings[glyphIndex];
    if (!charString) {
        return null;
    }
    const path: PdfCffPathCommand[] = [];
    const stack: number[] = [];
    let x = 0;
    let y = 0;
    let pathOpen = false;
    let hintCount = 0;
    const fdIndex = parsed.fdSelect[glyphIndex] ?? 0;
    const localSubrs = parsed.fdLocalSubrs[fdIndex] ?? parsed.privateData.localSubrs;
    const closePath = () => {
        if (pathOpen) {
            path.push({ type: 'closePath' });
            pathOpen = false;
        }
    };
    const moveBy = (dx: number, dy: number) => {
        closePath();
        x += dx;
        y += dy;
        path.push({ type: 'moveTo', x, y });
        pathOpen = true;
    };
    const lineBy = (dx: number, dy: number) => {
        x += dx;
        y += dy;
        path.push({ type: 'lineTo', x, y });
        pathOpen = true;
    };
    const curveBy = (dx1: number, dy1: number, dx2: number, dy2: number, dx3: number, dy3: number) => {
        const x1 = x + dx1;
        const y1 = y + dy1;
        const x2 = x1 + dx2;
        const y2 = y1 + dy2;
        x = x2 + dx3;
        y = y2 + dy3;
        path.push({ type: 'curveTo', x1, y1, x2, y2, x3: x, y3: y });
        pathOpen = true;
    };
    const curveTo = (x1: number, y1: number, x2: number, y2: number, x3: number, y3: number) => {
        x = x3;
        y = y3;
        path.push({ type: 'curveTo', x1, y1, x2, y2, x3, y3 });
        pathOpen = true;
    };
    const curveVerticalThenHorizontal = (args: number[], index: number) => {
        const dy1 = args[index++] ?? 0;
        const dx2 = args[index++] ?? 0;
        const dy2 = args[index++] ?? 0;
        const dx3 = args[index++] ?? 0;
        const dy3 = args.length - index === 1 ? args[index++] ?? 0 : 0;
        curveBy(0, dy1, dx2, dy2, dx3, dy3);
        return index;
    };
    const curveHorizontalThenVertical = (args: number[], index: number) => {
        const dx1 = args[index++] ?? 0;
        const dx2 = args[index++] ?? 0;
        const dy2 = args[index++] ?? 0;
        const dy3 = args[index++] ?? 0;
        const dx3 = args.length - index === 1 ? args[index++] ?? 0 : 0;
        curveBy(dx1, 0, dx2, dy2, dx3, dy3);
        return index;
    };
    const takeArgs = (count: number) => {
        const args = stack.slice(-count);
        stack.length = 0;
        return args;
    };
    const clearStemHints = () => {
        const hintOperands = stack.length % 2 === 1 ? stack.length - 1 : stack.length;
        hintCount += Math.max(0, hintOperands / 2);
        stack.length = 0;
    };
    const run = (data: Buffer, depth: number) => {
        if (depth > 32) {
            return false;
        }
        for (let offset = 0; offset < data.length;) {
            const number = readType2Number(data, offset);
            if (number) {
                stack.push(number.value);
                offset = number.offset;
                continue;
            }
            let operator = String(data[offset] ?? 0);
            offset += 1;
            if (operator === '12') {
                operator = `12 ${data[offset++] ?? 0}`;
            }
            switch (operator) {
                case '1':
                case '3':
                case '18':
                case '23':
                    clearStemHints();
                    break;
                case '19':
                case '20':
                    clearStemHints();
                    offset += Math.ceil(hintCount / 8);
                    break;
                case '4': {
                    const [dy = 0] = takeArgs(1);
                    moveBy(0, dy);
                    break;
                }
                case '5': {
                    const args = takeArgs(stack.length);
                    for (let index = 0; index + 1 < args.length; index += 2) {
                        lineBy(args[index] ?? 0, args[index + 1] ?? 0);
                    }
                    break;
                }
                case '6': {
                    const args = takeArgs(stack.length);
                    let horizontal = true;
                    for (const value of args) {
                        lineBy(horizontal ? value : 0, horizontal ? 0 : value);
                        horizontal = !horizontal;
                    }
                    break;
                }
                case '7': {
                    const args = takeArgs(stack.length);
                    let vertical = true;
                    for (const value of args) {
                        lineBy(vertical ? 0 : value, vertical ? value : 0);
                        vertical = !vertical;
                    }
                    break;
                }
                case '8': {
                    const args = takeArgs(stack.length);
                    for (let index = 0; index + 5 < args.length; index += 6) {
                        curveBy(args[index] ?? 0, args[index + 1] ?? 0, args[index + 2] ?? 0, args[index + 3] ?? 0, args[index + 4] ?? 0, args[index + 5] ?? 0);
                    }
                    break;
                }
                case '10': {
                    const subr = (stack.pop() ?? 0) + subrBias(localSubrs.length);
                    const subrBytes = localSubrs[subr];
                    if (subrBytes) {
                        run(subrBytes, depth + 1);
                    }
                    break;
                }
                case '11':
                    return true;
                case '14':
                    closePath();
                    stack.length = 0;
                    return true;
                case '21': {
                    const [dx = 0, dy = 0] = takeArgs(2);
                    moveBy(dx, dy);
                    break;
                }
                case '22': {
                    const [dx = 0] = takeArgs(1);
                    moveBy(dx, 0);
                    break;
                }
                case '24': {
                    const args = takeArgs(stack.length);
                    let index = 0;
                    for (; index + 7 < args.length; index += 6) {
                        curveBy(args[index] ?? 0, args[index + 1] ?? 0, args[index + 2] ?? 0, args[index + 3] ?? 0, args[index + 4] ?? 0, args[index + 5] ?? 0);
                    }
                    if (index + 1 < args.length) {
                        lineBy(args[index] ?? 0, args[index + 1] ?? 0);
                    }
                    break;
                }
                case '25': {
                    const args = takeArgs(stack.length);
                    let index = 0;
                    for (; args.length - index > 6 && index + 1 < args.length; index += 2) {
                        lineBy(args[index] ?? 0, args[index + 1] ?? 0);
                    }
                    if (index + 5 < args.length) {
                        curveBy(args[index] ?? 0, args[index + 1] ?? 0, args[index + 2] ?? 0, args[index + 3] ?? 0, args[index + 4] ?? 0, args[index + 5] ?? 0);
                    }
                    break;
                }
                case '26': {
                    const args = takeArgs(stack.length);
                    let index = 0;
                    let dx1 = 0;
                    if (args.length % 4 === 1) {
                        dx1 = args[index++] ?? 0;
                    }
                    for (; index + 3 < args.length; index += 4) {
                        curveBy(dx1, args[index] ?? 0, args[index + 1] ?? 0, args[index + 2] ?? 0, 0, args[index + 3] ?? 0);
                        dx1 = 0;
                    }
                    break;
                }
                case '27': {
                    const args = takeArgs(stack.length);
                    let index = 0;
                    let dy1 = 0;
                    if (args.length % 4 === 1) {
                        dy1 = args[index++] ?? 0;
                    }
                    for (; index + 3 < args.length; index += 4) {
                        curveBy(args[index] ?? 0, dy1, args[index + 1] ?? 0, args[index + 2] ?? 0, args[index + 3] ?? 0, 0);
                        dy1 = 0;
                    }
                    break;
                }
                case '29': {
                    const subr = (stack.pop() ?? 0) + subrBias(parsed.globalSubrs.length);
                    const subrBytes = parsed.globalSubrs[subr];
                    if (subrBytes) {
                        run(subrBytes, depth + 1);
                    }
                    break;
                }
                case '30':
                case '31': {
                    const args = takeArgs(stack.length);
                    let index = 0;
                    let verticalFirst = operator === '30';
                    while (index + 3 < args.length) {
                        index = verticalFirst
                            ? curveVerticalThenHorizontal(args, index)
                            : curveHorizontalThenVertical(args, index);
                        verticalFirst = !verticalFirst;
                    }
                    break;
                }
                case '12 34': {
                    const [dx1 = 0, dx2 = 0, dy2 = 0, dx3 = 0, dx4 = 0, dx5 = 0, dx6 = 0] = takeArgs(7);
                    curveBy(dx1, 0, dx2, dy2, dx3, 0);
                    curveBy(dx4, 0, dx5, -dy2, dx6, 0);
                    break;
                }
                case '12 35': {
                    const args = takeArgs(13);
                    curveBy(args[0] ?? 0, args[1] ?? 0, args[2] ?? 0, args[3] ?? 0, args[4] ?? 0, args[5] ?? 0);
                    curveBy(args[6] ?? 0, args[7] ?? 0, args[8] ?? 0, args[9] ?? 0, args[10] ?? 0, args[11] ?? 0);
                    break;
                }
                case '12 36': {
                    const args = takeArgs(9);
                    const y0 = y;
                    const x1 = x + (args[0] ?? 0);
                    const y1 = y + (args[1] ?? 0);
                    const x2 = x1 + (args[2] ?? 0);
                    const y2 = y1 + (args[3] ?? 0);
                    const x3 = x2 + (args[4] ?? 0);
                    curveTo(x1, y1, x2, y2, x3, y2);
                    const x4 = x + (args[5] ?? 0);
                    const x5 = x4 + (args[6] ?? 0);
                    const y5 = y + (args[7] ?? 0);
                    const x6 = x5 + (args[8] ?? 0);
                    curveTo(x4, y, x5, y5, x6, y0);
                    break;
                }
                case '12 37': {
                    const args = takeArgs(11);
                    const x0 = x;
                    const y0 = y;
                    curveBy(args[0] ?? 0, args[1] ?? 0, args[2] ?? 0, args[3] ?? 0, args[4] ?? 0, args[5] ?? 0);
                    const x4 = x + (args[6] ?? 0);
                    const y4 = y + (args[7] ?? 0);
                    const x5 = x4 + (args[8] ?? 0);
                    const y5 = y4 + (args[9] ?? 0);
                    const x6 = Math.abs(x5 - x0) > Math.abs(y5 - y0) ? x5 + (args[10] ?? 0) : x5;
                    const y6 = Math.abs(x5 - x0) > Math.abs(y5 - y0) ? y5 : y5 + (args[10] ?? 0);
                    curveTo(x4, y4, x5, y5, x6, y6);
                    break;
                }
                default:
                    stack.length = 0;
                    break;
            }
        }
        return true;
    };
    run(charString, 0);
    return path.length > 0 ? path : null;
}

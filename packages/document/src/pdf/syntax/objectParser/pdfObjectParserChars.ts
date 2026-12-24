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
export function isPdfWhitespace(char: string) {
    return char === '\x00' || char === '\t' || char === '\n' || char === '\f' || char === '\r' || char === ' ';
}
export function isPdfDelimiter(char: string) {
    return isPdfWhitespace(char) || ['(', ')', '<', '>', '[', ']', '{', '}', '/', '%'].includes(char);
}

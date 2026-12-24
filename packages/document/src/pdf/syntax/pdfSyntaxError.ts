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
export class PdfSyntaxError extends SyntaxError {
    declare streamObject?: { objectNumber: number; generationNumber: number; offset: number };
    declare lengthRef?: import('./valueTypes.js').PdfRefValue;
    readonly offset: number;
    readonly code: 'invalid-syntax' | 'unexpected-end' | 'depth-limit' | 'duplicate-key';

    constructor(message: string, offset: number, code: PdfSyntaxError['code'] = 'invalid-syntax') {
        super(`${message} (byte ${offset})`);
        this.name = 'PdfSyntaxError';
        this.offset = offset;
        this.code = code;
    }
}

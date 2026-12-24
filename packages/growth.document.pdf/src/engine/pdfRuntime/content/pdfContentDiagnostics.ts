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
import { optionalField } from '@mokrew/contracts/field-values';
import type { PdfContentStreamAst, PdfDisplayDiagnosticSnapshot } from '../pdfTypes.js';
import { validatePdfContentStreamAst } from './pdfContentStream.js';
export function appendPdfContentDiagnostics(diagnostics: PdfDisplayDiagnosticSnapshot[], ast: PdfContentStreamAst, pageNumber: number): void {
    for (const diagnostic of ast.diagnostics ?? validatePdfContentStreamAst(ast)) {
        diagnostics.push({
            code: diagnostic.code,
            severity: diagnostic.severity,
            source: 'pdf-content',
            message: diagnostic.message,
            pageNumber,
            ...optionalField('operator', diagnostic.operator),
            ...optionalField('sourceSpan', diagnostic.sourceSpan),
        });
    }
}

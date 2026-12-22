// @ts-nocheck
import { validatePdfContentStreamAst } from './pdfContentStream.js';
export function appendPdfContentDiagnostics(diagnostics, ast, pageNumber) {
    for (const diagnostic of ast.diagnostics ?? validatePdfContentStreamAst(ast)) {
        diagnostics.push({
            code: diagnostic.code,
            severity: diagnostic.severity,
            source: 'pdf-content',
            message: diagnostic.message,
            pageNumber,
            operator: diagnostic.operator,
            sourceSpan: diagnostic.sourceSpan,
        });
    }
}

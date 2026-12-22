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
            operator: diagnostic.operator,
            sourceSpan: diagnostic.sourceSpan,
        });
    }
}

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

export class PdfSyntaxError extends SyntaxError {
    readonly offset: number;
    readonly code: 'invalid-syntax' | 'unexpected-end' | 'depth-limit' | 'duplicate-key';

    constructor(message: string, offset: number, code: PdfSyntaxError['code'] = 'invalid-syntax') {
        super(`${message} (byte ${offset})`);
        this.name = 'PdfSyntaxError';
        this.offset = offset;
        this.code = code;
    }
}

export type PptxSourceDiagnostic = {
  readonly code: 'invalid-signature' | 'invalid-archive' | 'invalid-presentation' | 'broken-relationship'
    | 'unavailable-markup-namespace' | 'invalid-markup';
  readonly message: string;
  readonly location: {
    readonly partPath?: string;
    readonly relationshipId?: string;
    readonly target?: string;
    readonly byteStart?: number;
    readonly byteEnd?: number;
    readonly characterStart?: number;
  };
};

export class PptxParseError extends Error {
  readonly diagnostic: PptxSourceDiagnostic;

  constructor(diagnostic: PptxSourceDiagnostic, cause?: unknown) {
    const where = diagnostic.code === 'unavailable-markup-namespace' && diagnostic.location.partPath
      ? ' (' + diagnostic.location.partPath + ')' : '';
    super(diagnostic.message + where, { cause });
    this.name = 'PptxParseError';
    this.diagnostic = Object.freeze({
      ...diagnostic,
      location: Object.freeze({ ...diagnostic.location }),
    });
  }
}

export function pptxParseFailure(code: PptxSourceDiagnostic['code'], cause: unknown,
  location: PptxSourceDiagnostic['location']): PptxParseError {
  if (cause instanceof PptxParseError) return cause;
  return new PptxParseError({ code, message: cause instanceof Error ? cause.message : String(cause), location }, cause);
}

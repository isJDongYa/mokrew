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
export type PptxMissingTarget = Readonly<{
  sourcePart: string;
  partPath: string;
  relationshipId: string;
  target: string;
  resolvedTarget: string;
}>;

export type PptxSourceDiagnostic = {
  readonly code: 'invalid-signature' | 'invalid-archive' | 'invalid-presentation' | 'broken-relationship'
    | 'unavailable-markup-namespace' | 'invalid-markup';
  readonly message: string;
  readonly missingCommentReferences?: readonly Readonly<{ partPath: string; relationshipId: string }>[];
  readonly missingTargetCount?: number;
  readonly missingTargets?: readonly PptxMissingTarget[];
  readonly location: {
    readonly partPath?: string;
    readonly relationshipId?: string;
    readonly target?: string;
    readonly element?: string;
    readonly byteStart?: number;
    readonly byteEnd?: number;
    readonly characterStart?: number;
  };
};

// User-visible notices only include short XML identifiers, never a URL
// or unbounded text from an invalid relationship.
export function pptxRelationshipHint(id?: string): string {
  return id && /^[a-zA-Z_][a-zA-Z0-9_.-]{0,63}$/u.test(id) ? ' [' + id + ']' : '';
}

export class PptxParseError extends Error {
  readonly diagnostic: PptxSourceDiagnostic;

  constructor(diagnostic: PptxSourceDiagnostic, cause?: unknown) {
    const where = diagnostic.code === 'unavailable-markup-namespace' && diagnostic.location.partPath
      ? ' (' + diagnostic.location.partPath + ')' : '';
    super(diagnostic.message + where, { cause });
    this.name = 'PptxParseError';
    this.diagnostic = Object.freeze({
      ...diagnostic,
      ...(diagnostic.missingCommentReferences ? {
        missingCommentReferences: Object.freeze(diagnostic.missingCommentReferences.map(item => Object.freeze({ ...item }))),
      } : {}),
      ...(diagnostic.missingTargets ? {
        missingTargets: Object.freeze(diagnostic.missingTargets.map(item => Object.freeze({ ...item }))),
      } : {}),
      location: Object.freeze({ ...diagnostic.location }),
    });
  }
}

export function pptxParseFailure(code: PptxSourceDiagnostic['code'], cause: unknown,
  location: PptxSourceDiagnostic['location']): PptxParseError {
  if (cause instanceof PptxParseError) return cause;
  return new PptxParseError({ code, message: cause instanceof Error ? cause.message : String(cause), location }, cause);
}

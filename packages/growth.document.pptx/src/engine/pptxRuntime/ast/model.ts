export const PPTX_PRESENTATION_AST_KIND = 'pptx.presentation-ast';

export type PptxPresentationSnapshot<Presentation = unknown> = {
  readonly kind: typeof PPTX_PRESENTATION_AST_KIND;
  readonly presentation: Presentation;
  readonly source?: { readonly opaqueMarkup?: readonly import('./opaqueMarkup.js').PptxOpaqueMarkup[] };
  readonly resourcePaths: readonly string[];
  readonly resourceMimeTypes?: Readonly<Record<string, string>>;
  readonly deliveryCopy?: import('./deliveryCopy.js').DeliveryPolicy;
  readonly signatureRemoval?: true;
  readonly identityConflicts?: readonly { code: string; shapeId: string; partPath: string; message: string }[];
};

export function assertPptxPresentationAst(ast: unknown): asserts ast is PptxPresentationSnapshot {
  const snapshot = ast as Partial<PptxPresentationSnapshot> | undefined;
  if (!snapshot || snapshot.kind !== PPTX_PRESENTATION_AST_KIND || !snapshot.presentation) {
    throw new TypeError('PPTX presentation AST is invalid');
  }
}

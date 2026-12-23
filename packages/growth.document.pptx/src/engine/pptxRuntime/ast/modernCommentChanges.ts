import { copiedPptxCommentId } from '../presentation/modernCommentCopies.js';

export function copyPptxModernCommentAnchor(anchor: Record<string, any>, sourceSlideId: string, copySlideId: string, creationId: number | undefined) {
  if (anchor?.kind === 'multiple') return Object.freeze({
    ...anchor,
    targets: Object.freeze(anchor.targets.map((target: any) => copyPptxModernCommentAnchor(target, sourceSlideId, copySlideId, creationId))),
  });
  return anchor?.slideId === sourceSlideId ? Object.freeze({
    ...anchor, slideId: copySlideId,
    ...(creationId !== undefined && anchor.slideCreationId !== undefined ? { slideCreationId: creationId } : {}),
  }) : anchor;
}

export function copyPptxModernCommentChanges(changes: readonly import('../presentationTypes.js').PresentationEdit[], sourceSlideId: string, copySlideId: string, creationId: number | undefined) {
  const copyId = (value: string) => copiedPptxCommentId(value, copySlideId);
  const copyAnchor = (fields: Record<string, any>) => !fields.anchor ? fields : {
    ...fields, anchor: copyPptxModernCommentAnchor(fields.anchor, sourceSlideId, copySlideId, creationId),
  };
  return Object.freeze((changes ?? []).filter(({ slideId }) => slideId === sourceSlideId).map((change) => {
    const { kind, commentId, replyId, node, fields } = change;
    const copy: import('../presentationTypes.js').PresentationEdit = { ...change, slideId: copySlideId };
    if (commentId !== undefined) copy.commentId = copyId(commentId);
    if (replyId !== undefined) copy.replyId = copyId(replyId);
    if (kind === 'insertThread' || kind === 'insertReply') {
      if (!node?.id) throw new Error('PPTX copied comment node is missing its ID');
      copy.node = Object.freeze({ ...copyAnchor(node), id: copyId(node.id) });
    }
    if (fields) copy.fields = Object.freeze(copyAnchor(fields));
    return Object.freeze(copy);
  }));
}

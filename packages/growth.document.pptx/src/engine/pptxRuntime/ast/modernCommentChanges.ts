// @ts-nocheck
import { copiedPptxCommentId } from '../presentation/modernCommentCopies.js';

export function copyPptxModernCommentAnchor(anchor, sourceSlideId, copySlideId) {
  if (anchor?.kind === 'multiple') return Object.freeze({
    ...anchor,
    targets: Object.freeze(anchor.targets.map(target => copyPptxModernCommentAnchor(target, sourceSlideId, copySlideId))),
  });
  return anchor?.slideId === sourceSlideId ? Object.freeze({ ...anchor, slideId: copySlideId }) : anchor;
}

export function copyPptxModernCommentChanges(changes, sourceSlideId, copySlideId) {
  const copyId = (value) => copiedPptxCommentId(value, copySlideId);
  const copyAnchor = (fields) => !fields.anchor ? fields : {
    ...fields, anchor: copyPptxModernCommentAnchor(fields.anchor, sourceSlideId, copySlideId),
  };
  return Object.freeze((changes ?? []).filter(({ slideId }) => slideId === sourceSlideId).map((change) => {
    const { kind, commentId, replyId, node, fields } = change;
    const copy = { ...change, slideId: copySlideId };
    if (commentId !== undefined) copy.commentId = copyId(commentId);
    if (replyId !== undefined) copy.replyId = copyId(replyId);
    if (kind === 'insertThread' || kind === 'insertReply') {
      copy.node = Object.freeze({ ...copyAnchor(node), id: copyId(node.id) });
    }
    if (fields) copy.fields = Object.freeze(copyAnchor(fields));
    return Object.freeze(copy);
  }));
}

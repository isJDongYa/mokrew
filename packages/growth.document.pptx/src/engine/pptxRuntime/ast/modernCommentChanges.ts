// @ts-nocheck
import { copiedPptxCommentId } from '../presentation/modernCommentCopies.js';

export function copyPptxModernCommentChanges(changes, sourceSlideId, copySlideId) {
  const copyId = (value) => copiedPptxCommentId(value, copySlideId);
  const copyAnchor = (fields) => fields.anchor?.slideId === sourceSlideId
    ? { ...fields, anchor: Object.freeze({ ...fields.anchor, slideId: copySlideId }) } : fields;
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

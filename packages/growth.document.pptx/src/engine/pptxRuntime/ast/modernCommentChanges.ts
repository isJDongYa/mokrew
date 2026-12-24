import type { PresentationEdit } from '../presentationTypes.js';
import { copiedPptxCommentId } from '../presentation/modernCommentCopies.js';

type CommentFields = NonNullable<PresentationEdit['fields']>;
type Anchor = NonNullable<CommentFields['anchor']>;
type Target = Extract<Anchor, { targets: readonly object[] }>['targets'][number];

export function copyPptxModernCommentAnchor(anchor: Anchor | undefined, sourceSlideId: string, copySlideId: string, creationId: number | undefined) {
  const copy = (target: Target): Target => 'slideId' in target && target.slideId === sourceSlideId ? Object.freeze({
    ...target, slideId: copySlideId,
    ...(creationId !== undefined && target.slideCreationId !== undefined ? { slideCreationId: creationId } : {}),
  }) : target;
  if (!anchor || !('slideId' in anchor || 'targets' in anchor)) return anchor;
  return 'targets' in anchor ? Object.freeze({
    ...anchor,
    targets: Object.freeze(anchor.targets.map(copy)),
  }) : copy(anchor);
}

export function copyPptxModernCommentChanges(changes: readonly PresentationEdit[], sourceSlideId: string, copySlideId: string, creationId: number | undefined) {
  const copyId = (value: string) => copiedPptxCommentId(value, copySlideId);
  const copyAnchor = (fields: CommentFields) => !fields.anchor ? fields : {
    ...fields, anchor: copyPptxModernCommentAnchor(fields.anchor, sourceSlideId, copySlideId, creationId),
  };
  return Object.freeze((changes ?? []).filter(({ slideId }) => slideId === sourceSlideId).map((change) => {
    const { kind, commentId, replyId, node, fields } = change;
    const copy: PresentationEdit = { ...change, slideId: copySlideId };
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

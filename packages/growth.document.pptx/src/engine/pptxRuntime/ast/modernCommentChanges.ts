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
import type { ModernCommentEdit, CommentAnchor as Anchor } from '../presentation/modernComments.js';
import { copiedPptxCommentId } from '../presentation/modernCommentCopies.js';

type Target = Extract<Anchor, { targets: readonly object[] }>['targets'][number];

export function copyPptxModernCommentAnchor(anchor: Anchor, sourceSlideId: string, copySlideId: string, creationId: number | undefined): Anchor;
export function copyPptxModernCommentAnchor(anchor: Anchor | undefined, sourceSlideId: string, copySlideId: string, creationId: number | undefined): Anchor | undefined;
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

export function copyPptxModernCommentChanges(changes: readonly ModernCommentEdit[], sourceSlideId: string, copySlideId: string, creationId: number | undefined) {
  const copyId = (value: string) => copiedPptxCommentId(value, copySlideId);
  const copyAnchor = (anchor: Anchor) => copyPptxModernCommentAnchor(anchor, sourceSlideId, copySlideId, creationId);
  return Object.freeze(changes.filter(({ slideId }) => slideId === sourceSlideId).map((change): ModernCommentEdit => {
    if (change.kind === 'insertThread') {
      const node = Object.freeze({ ...change.node, id: copyId(change.node.id), anchor: copyAnchor(change.node.anchor) });
      return Object.freeze({ ...change, slideId: copySlideId, node });
    }
    const target = { slideId: copySlideId, commentId: copyId(change.commentId),
      ...(change.replyId !== undefined ? { replyId: copyId(change.replyId) } : {}) };
    if (change.kind === 'insertReply') {
      return Object.freeze({ ...change, ...target, node: Object.freeze({ ...change.node, id: copyId(change.node.id) }) });
    }
    if (change.kind === 'update' && change.fields.anchor) {
      return Object.freeze({ ...change, ...target, fields: Object.freeze({ ...change.fields, anchor: copyAnchor(change.fields.anchor) }) });
    }
    return Object.freeze({ ...change, ...target });
  }));
}

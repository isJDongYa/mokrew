import { writePptxModernCommentChange } from '../presentation/modernComments.js';

export function writePptxModernComments(entries: Map<string, Uint8Array>, ast: {
  readonly modernCommentEdits?: readonly Parameters<typeof writePptxModernCommentChange>[1][];
}) {
  for (const change of ast.modernCommentEdits ?? []) writePptxModernCommentChange(entries, change);
}

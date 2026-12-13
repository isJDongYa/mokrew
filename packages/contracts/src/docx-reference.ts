import { createHash } from 'node:crypto';

type Fields = Record<string,unknown>;

// A stale-address guard, independent of access control. The caller must
// authorize the document before resolving a reference. Do not put a source
// path or a user's document text in a returned reference.
export function docxNodeReference(key: string, scope: string, id: string, story?: string, review = 'markup'): string {
  return createHash('sha256').update(JSON.stringify(['docx.ref.1',key,scope,id,story,review])).digest('hex');
}

export function checkDocxReference(ref: unknown, key: string | undefined, scope: string,
  id: unknown, story?: unknown, review?: unknown): void {
  if (ref === undefined) return;
  if (!key || typeof ref !== 'string' || typeof id !== 'string' || !id ||
      ref !== docxNodeReference(key,scope,id,story as string|undefined,review as string|undefined)) {
    throw Object.assign(new Error('Word nodeRef 与当前文档、版本或节点不匹配，请重新读取。'),
      {code:'docx-reference-mismatch',action:'refresh'});
  }
}

// A persisted command must be usable by recovery in a new session. Resolve
// the original caller's references before storing any operation, including
// references on individual ranges and the children of a batch.
export function resolveDocxReferences(command:Fields, key:string):Fields {
  const resolve = (item:Fields):Fields => {
    if (!item || typeof item !== 'object' || item.nodeRef === undefined) return item;
    const {nodeRef,...operation} = item;
    checkDocxReference(nodeRef,key,'paragraph',item.paragraphId);
    return operation;
  };
  const op = resolve(command);
  if (op.kind === 'document.batch' && Array.isArray(op.commands)) return {
    ...op, commands:op.commands.map(part=>part && typeof part === 'object' && part.kind !== 'document.batch'
      ? resolveDocxReferences(part,key) : part),
  };
  if (op.kind === 'word.replaceFoundRanges' && Array.isArray(op.ranges))
    return {...op, ranges:op.ranges.map(resolve)};
  return op;
}

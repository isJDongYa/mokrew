import { isList } from '@mokrew/contracts/field-values';
// Source relationships and XML fragments can refer to displaced assets needed
// for undo. Only live semantic nodes are authorities for an export selection.
export function pptxDependencyUsage(deck: unknown) {
  const resources = new Set<string>(), hyperlinks = new Set<string>(), embedded = new Set<string>();
  const seen = new WeakSet<object>();
  const visit = (value: unknown) => {
    if (!value || typeof value !== 'object' || seen.has(value) || ArrayBuffer.isView(value)) return;
    seen.add(value);
    if (isList(value)) {
      for (const item of value) visit(item);
      return;
    }
    const node = value as Record<string, unknown>;
    if ((node.kind === 'external' || node.relationshipTargetMode === 'External') && typeof node.target === 'string') {
      hyperlinks.add(node.target);
    }
    for (const [key,child] of Object.entries(node)) {
      if (key === 'package' || key === 'meta' || key === 'syntax' || key === 'relationships' || key === 'sourceXml') continue;
      if (typeof child === 'string' && /[Rr]esourceId$/u.test(key)) resources.add(child);
      if (key === 'embeddedObject' && child && typeof child === 'object') {
        const attachment = child as Record<string,unknown>;
        const part = attachment.sourcePartPath ?? attachment.partPath ?? attachment.resourceId;
        if (typeof part === 'string') embedded.add(part);
      }
      visit(child);
    }
  };
  visit(deck);
  return { resources, hyperlinks, embedded };
}

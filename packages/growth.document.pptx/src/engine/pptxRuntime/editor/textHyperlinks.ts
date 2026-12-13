// @ts-nocheck
import { createHash } from 'node:crypto';
import { validateSafePptxHyperlinkTarget } from '../presentation/editorTextTransition.js';

// Bind references to the live slide without changing the imported relationship set.
export function pptxTextLinks(ast, slide, part, profile) {
  const source = ast.importedRelationships?.[part] ?? ast.source.relationshipSets.find(set => set.sourcePart === part)?.relationships ?? [];
  const links = { ...ast.textLinks?.[slide.id] };
  const byId = new Map([...source, ...Object.values(links)].map(link => [link.id, link]));
  function linkFor(value) {
    if (!value || typeof value !== 'object' || !['internal', 'external'].includes(value.kind)
      || typeof value.target !== 'string' || !value.target.trim()) throw new TypeError('Invalid PPTX text hyperlink');
    const { target, kind, relationshipId } = value;
    const matches = link => kind === 'external'
      ? link?.type.endsWith('/hyperlink') && link.targetMode === 'External' && link.target === target
      : link?.type.endsWith('/slide') && link.targetMode === 'Internal' && link.resolvedTarget === target;
    if (relationshipId !== undefined || kind === 'internal') {
      if (!matches(byId.get(relationshipId))) throw new Error('PPTX text hyperlink relationship is stale or mismatched');
      return { kind, target, relationshipId };
    }
    validateSafePptxHyperlinkTarget(target);
    const existing = [...byId.values()].find(matches);
    if (existing) return { kind, target, relationshipId: existing.id };
    const stem = 'rIdMokrewLink' + createHash('sha256').update(target).digest('hex').slice(0, 24);
    let id = stem;
    for (let i = 1; byId.has(id); i++) id = stem + '_' + i;
    links[id] = { id, type: profile.relationshipAttributes + '/hyperlink', targetMode: 'External', target };
    byId.set(id, links[id]);
    return { kind, target, relationshipId: id };
  }
  return { linkFor, links };
}

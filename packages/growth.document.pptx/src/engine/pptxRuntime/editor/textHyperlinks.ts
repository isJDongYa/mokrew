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
import { optionalField } from '@mokrew/contracts/field-values';
import type { PresentationTextLink, PresentationNamespaces, PresentationSlide, PresentationSnapshot } from '../presentationTypes.js';
import { relativeTarget } from '../presentation/editorXmlSupport.js';
import { createHash } from 'node:crypto';
import { validateSafePptxHyperlinkTarget } from '../presentation/editorTextTransition.js';

// Bind references to the live slide without changing the imported relationship set.
export function pptxTextLinks(ast: PresentationSnapshot, slide: PresentationSlide, part: string, profile: Pick<PresentationNamespaces, 'relationshipAttributes'>) {
  const source = ast.importedRelationships?.[part] ?? ast.source.relationshipSets.find((set) => set.sourcePart === part)?.relationships ?? [];
  const links = { ...ast.textLinks?.[slide.id] };
  const byId = new Map([...source, ...Object.values(links)].map(link => [link.id, link]));
  function linkFor(value: { kind?: string; target?: string; relationshipId?: string; targetSlideId?: string } | undefined) {
    if (!value || typeof value !== 'object' || !value.kind || !['internal', 'external'].includes(value.kind)) {
      throw new TypeError('Invalid PPTX text hyperlink');
    }
    const { kind, relationshipId } = value;
    const internal = kind === 'internal';
    const destination = !internal ? undefined : ast.presentation.slides.find((page) => value.targetSlideId !== undefined
      ? page.id === value.targetSlideId : page.partPath === value.target);
    if (internal && (!destination || (value.target !== undefined && destination.partPath !== value.target))) {
      throw new Error('PPTX text hyperlink destination is stale or mismatched');
    }
    const target = internal ? destination?.partPath : value.target;
    if (typeof target !== 'string' || !target.trim()) throw new TypeError('Invalid PPTX text hyperlink');
    const matches = (link: PresentationTextLink | undefined) => kind === 'external'
      ? link?.type.endsWith('/hyperlink') && link.targetMode === 'External' && link.target === target
      : link?.type.endsWith('/slide') && link.targetMode === 'Internal' && link.resolvedTarget === target;
    if (relationshipId !== undefined) {
      if (!matches(byId.get(relationshipId))) throw new Error('PPTX text hyperlink relationship is stale or mismatched');
      return { kind, target, relationshipId };
    }
    if (!internal) validateSafePptxHyperlinkTarget(target);
    const existing = [...byId.values()].find(matches);
    if (existing) return { kind, target, relationshipId: existing.id };
    const stem = 'rIdMokrewLink' + createHash('sha256').update(target).digest('hex').slice(0, 24);
    let id = stem;
    for (let i = 1; byId.has(id); i++) id = stem + '_' + i;
    const link: PresentationTextLink = internal ? { id, type: profile.relationshipAttributes + '/slide', targetMode: 'Internal',
      target: relativeTarget(slide.partPath, target), resolvedTarget: target, ...optionalField('targetSlideId', destination?.id) } : { id, type: profile.relationshipAttributes + '/hyperlink', targetMode: 'External', target };
    links[id] = link;
    byId.set(id, link);
    return { kind, target, relationshipId: id };
  }
  return { linkFor, links };
}

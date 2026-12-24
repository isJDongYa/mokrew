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
import type { OfficeAnchor } from '@mokrew/contracts/references';
import { optionalField, object as obj, records as list, type Fields } from '@mokrew/contracts/field-values';
import { pdfNativeTextSelection, type PdfSelection } from './pdf-selection.js';
import type { mountPdfReader } from './pdf-reader.js';

type Anchor = Extract<OfficeAnchor, { format: 'pdf' }>;

export function pdfConversationAnchor(target: Element, pdfTarget: PdfSelection, pageSizes: unknown): Anchor | undefined {
  const selected = pdfNativeTextSelection(pdfTarget);
  const address = (value: Fields | undefined) => {
    const explicit = obj(value?.editTarget);
    if (Object.keys(explicit).length) return explicit;
    const selection = obj(value?.astSelection);
    if (typeof selection.nodeId === 'string') return selection;
    const keys = ['id', 'key', 'objectRef', 'ref', 'name', 'resourceId', 'streamObjectNumber', 'streamGenerationNumber', 'operatorIndex', 'paintOrder', 'formName',
      'nodeId', 'documentId', 'revision', 'occurrenceId'];
    return Object.fromEntries(keys.flatMap(key => value?.[key] === undefined ? [] : [[key, value[key]]]));
  };
  const targets: NonNullable<Anchor['targets']> =
    (pdfTarget.objects ?? []).map(item => ({ type: item.kind, address: address(item.value) }));
  if (pdfTarget.nativeTextRange) for (const endpoint of ['anchor', 'focus'] as const) {
    const point = pdfTarget.nativeTextRange[endpoint];
    targets.push({ type: 'text-' + endpoint, address: { ...address(point.item), offset: point.offset } });
  }
  for (const [kind, value] of [['text', selected ? undefined : pdfTarget.text], ['annotation', pdfTarget.annotation],
    ['field', pdfTarget.field], ['image', pdfTarget.image], ['path', pdfTarget.path], ['form', pdfTarget.form]] as const) {
    if (value) targets.push({ type: kind, address: address(value) });
  }
  if (selected) targets.push({ type: 'text', address: selected.target });
  if (!targets.length && !pdfTarget.selectedArea && !target.closest('[data-document-page]')) return;
  if (!targets.some(item => typeof item.address.nodeId === 'string')) {
    const page = list(pageSizes).find(item => item.pageNumber === pdfTarget.page);
    const address = obj(page?.astSelection);
    if (typeof address.nodeId === 'string') targets.push({ type: 'page', address });
  }
  const box = pdfTarget.objects?.[0]?.bounds;
  return { format: 'pdf', page: pdfTarget.page, targets, ...optionalField('text', selected?.range), ...optionalField('rect', pdfTarget.box ?? (box ?
    { x: box[0], y: box[1], width: box[2] - box[0], height: box[3] - box[1] } : undefined)) };
}

export function revealPdfAnchor(anchor: Anchor, reader?: Pick<NonNullable<ReturnType<typeof mountPdfReader>>, 'jump' | 'showOcrRegion'>): boolean {
  if (!reader) return false;
  const box = anchor.rect;
  if (box) reader.showOcrRegion(anchor.page, [box.x, box.y, box.x + box.width, box.y + box.height]);
  else reader.jump(anchor.page);
  return true;
}

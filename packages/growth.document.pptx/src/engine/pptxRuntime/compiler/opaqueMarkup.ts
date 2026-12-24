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
import { type OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { modelPerspective, type PptxModel3d } from '../ast/model3d.js';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { OOXML_NAMESPACE, SUPPORTED_PPTX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { decodeOoxmlXmlSource, parseOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { capturePptxOpaqueMarkup, inactivePptxBranches, type PptxOpaqueMarkup, type MarkupAttribute, type AttributeRange } from '../ast/opaqueMarkup.js';

function key(record: PptxOpaqueMarkup) {
  // Introducing an Office transition or timing choice wraps the native owner.
  // Match that active subtree at its old address, keeping the physical path for
  // diagnostics and requiring the same extension identity and fingerprint.
  const parent = record.kind !== 'inactive-compatibility-branch' && record.scope.mc === OOXML_NAMESPACE.markupCompatibility
    ? record.parent.replace(/^(\/[^/]+)\/mc:AlternateContent\[\d+\]\/mc:Choice\[0\](?=\/(?:[^/:]+:)?(?:transition|timing)\[0\])/u, '$1')
    : record.parent;
  return JSON.stringify([parent, record.kind, record.namespaceUri, record.name]);
}

export function encodePptxXmlSource(text: string, template: Uint8Array) {
  const little = template[0] === 255 && template[1] === 254 || template[0] === 60 && template[1] === 0;
  const big = template[0] === 254 && template[1] === 255 || template[0] === 0 && template[1] === 60;
  const bom = template[0] === 255 || template[0] === 254 || template[0] === 239 && template[1] === 187 && template[2] === 191;
  const bytes = Buffer.from((bom ? '\ufeff' : '') + text, big || little ? 'utf16le' : 'utf8');
  return big ? bytes.swap16() : bytes;
}

export type ModelSlide = { partPath: string; models3d?: readonly PptxModel3d[] };

// Allow one typed field only when the active AST requests its exact value
// and the entire remaining syntax still belongs to the same original branch.
function cameraEdit(source: PptxOpaqueMarkup, current: PptxOpaqueMarkup, slides: readonly ModelSlide[]) {
  const before = source.camera, after = current.camera;
  if (!before || !after || !source.previewShapeId || before.remainder !== after.remainder) return;
  const models = slides.filter(slide => slide.partPath === source.partPath)
    .flatMap(slide => slide.models3d?.filter(model => model.drawingId === source.previewShapeId) ?? []);
  const field = models.length === 1 ? modelPerspective(models[0]) : undefined;
  if (field === undefined || String(Math.round(field * 60_000)) !== after.fov) return;
  return source.lexical.slice(0, before.start) + after.fov + source.lexical.slice(before.end);
}

// Run only during explicit compilation. Compare projected native syntax before
// substituting source lexemes so edits to active children are never undone.
export function restorePptxOpaqueMarkup(output: Map<string, Uint8Array>, original: ReadonlyMap<string, Uint8Array>,
  records: readonly PptxOpaqueMarkup[] | undefined, slides: readonly ModelSlide[] = []) {
  const rewritten = new Set<PptxOpaqueMarkup>();
  const parts = new Map<string, PptxOpaqueMarkup[]>();
  for (const record of records ?? []) {
    const part = record.partPath;
    if (!output.has(part) || original.get(part) === output.get(part)) continue;
    const group = parts.get(part) ?? [];
    group.push(record);
    parts.set(part, group);
  }
  for (const [part, expected] of parts) {
    const bytes = output.get(part);
    if (!bytes) continue;
    // Materialization may clone an intact part into a new Buffer. Matching
    // bytes already contain the exact original lexemes and inactive branches.
    const sourceBytes = original.get(part);
    if (sourceBytes && Buffer.compare(bytes, sourceBytes) === 0) continue;
    const raw = decodeOoxmlXmlSource(bytes);
    const locations = new WeakMap<OoxmlXmlElement, { start: number; end: number }>();
    const attributeLocations = new WeakMap<MarkupAttribute, AttributeRange>();
    const inactive = new WeakSet<OoxmlXmlElement>();
    const document = parseOoxmlXml(raw, part, { locations, attributeLocations });
    processMarkupCompatibility(document, SUPPORTED_PPTX_NAMESPACES, { onAlternate: inactivePptxBranches(inactive) });
    const byKey = new Map<string, PptxOpaqueMarkup[]>();
    // Sibling insertion, removal and reordering can change the physical
    // AlternateContent ordinal. Both model IDs must still identify one pair.
    const modelOwners = new Map<string, PptxOpaqueMarkup | null>();
    const occurrences = new Map<string, number>();
    const countKey = (item: PptxOpaqueMarkup) => JSON.stringify([item.shapeIds, item.namespaceUri, item.name, item.fingerprint]);
    for (const source of expected) {
      if (source.boundary === 'wrapper') continue;
      const id = countKey(source);
      occurrences.set(id, (occurrences.get(id) ?? 0) + 1);
    }
    capturePptxOpaqueMarkup(document as Parameters<typeof capturePptxOpaqueMarkup>[0], raw, part, locations, attributeLocations, inactive, record => {
      if (record.modelFrameId && record.previewShapeId) {
        for (const shape of new Set([record.modelFrameId, record.previewShapeId]))
          modelOwners.set(shape, modelOwners.has(shape) ? null : record);
      }
      const id = key(record), list = byKey.get(id) ?? [];
      const occurrence = countKey(record);
      const remaining = occurrences.get(occurrence);
      if (remaining === 0) throw new Error('PPTX 编译会重复保留扩展。' + part + ' ' + record.name);
      if (remaining !== undefined) occurrences.set(occurrence, remaining - 1);
      list.push(record);
      byKey.set(id, list);
    });
    const edits: { start: number; end: number; text: string }[] = [];
    const seen = new Map<string, number>();
    for (const source of expected) {
      const id = key(source), index = seen.get(id) ?? 0;
      seen.set(id, index + 1);
      let current = byKey.get(id)?.[index];
      if (source.modelFrameId && source.previewShapeId) {
        const pair = modelOwners.get(source.modelFrameId);
        if (!pair || pair !== modelOwners.get(source.previewShapeId)
          || pair.modelFrameId !== source.modelFrameId || pair.previewShapeId !== source.previewShapeId
          || pair.parent.replace(/\[\d+\]$/u, '') !== source.parent.replace(/\[\d+\]$/u, ''))
          throw new Error('PPTX 编译无法唯一定位保留扩展所属的模型与预览。' + part);
        current = pair;
        modelOwners.delete(source.modelFrameId);
        modelOwners.delete(source.previewShapeId);
      }
      const equivalent = current && current.fingerprint === source.fingerprint;
      const rebound = current && Object.keys(source.scope).some(prefix => current.scope[prefix] !== source.scope[prefix]);
      if (current && !rebound && !equivalent && source.camera) {
        const text = cameraEdit(source, current, slides);
        if (text !== undefined) {
          edits.push({ start: current.characterStart, end: current.characterEnd, text });
          continue;
        }
      }
      if (!current || rebound || !equivalent && source.boundary !== 'wrapper') {
        if (source.nativeWriter) {
          rewritten.add(source);
          continue;
        }
        throw new Error('PPTX 编译会丢失或更改保留扩展。' + part + ' ' + source.parent + ' ' + source.name);
      }
      if (!current || !equivalent || source.lexical === current.lexical) continue;
      edits.push({ start: current.characterStart, end: current.characterEnd, text: source.lexical });
    }
    if (!edits.length) continue;
    const result: string[] = [];
    let offset = 0;
    for (const change of edits.sort((a, b) => a.start - b.start || b.end - a.end)) {
      if (change.start < offset) continue; // Restoring the parent also restored this child.
      result.push(raw.slice(offset, change.start), change.text);
      offset = change.end;
    }
    output.set(part, encodePptxXmlSource(result.join('') + raw.slice(offset), bytes));
  }
  return rewritten;
}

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
import { shape, finite, list, text } from '@mokrew/contracts/response-checks';
import { object, isList, optionalField, type Fields } from '@mokrew/contracts/field-values';
import { pdfPageAt } from '@mokrew/document/pdf/document/pdfPageTree';
import { pdfEditTargets } from '@mokrew/document/pdf/document/pdfCommandInputs';
import { nonNativeChoices } from './pdfTextSource.js';
import type { createPdfDocumentAst } from './pdfDocumentAst.js';
import type { Pdf2DocumentEditCommand, PdfFormEdge, PdfFormFieldSnapshot } from '../pdfTypes.js';
import { inspectPdfVectorTarget } from '../editing/pdfPageVectorEditing.js';
import { validatePdfFormInstanceTarget } from '../editing/pdfFormObjectEditing.js';
import { isImageTarget, validatePdfImageOccurrenceCommand } from '../editing/pdfImagePlacementEditing.js';

type Tree = ReturnType<typeof createPdfDocumentAst>;
type Handle = { documentId: string; revision: number; nodeId: string };
type Command<K extends string> = Extract<Pdf2DocumentEditCommand, { kind: `pdf.${K}` }>;
type Target<K extends string> = Command<K> extends { target: infer T } ? T : never;
type Member =
  | { type: 'path'; target: Target<'deleteVectorPath'> }
  | { type: 'image'; target: Target<'deleteImage'> }
  | { type: 'form'; target: Target<'deleteFormInstance'> };
type Selection =
  | { operation: 'setFormFieldValue'; fieldName: string; objectHandle: Handle }
  | { operation: 'setAnnotationFlags' | 'moveAnnotation'; annotationId: string; objectHandle: Handle }
  | { operation: 'replaceText'; target: Target<'replaceText'> }
  | { operation: 'transformFormInstance'; target: Target<'deleteFormInstance'> & Handle & { formPath: { calls: PdfFormEdge[] } } }
  | { operation: 'replaceImageOccurrence'; imageName: string; target: Target<'replaceImageOccurrence'> }
  | { operation: 'deleteImage' | 'setImageCrop' | 'setImageOpacity' | 'setImagePlacement';
      imageName: string; target: Target<'deleteImage'> }
  | { operation: 'deleteVectorPath' | 'setVectorOutline' | 'setVectorVertices' | 'moveVectorShape'; target: Target<'deleteVectorPath'> }
  | { operation: 'deleteFormInstance'; target: Target<'deleteFormInstance'> }
  | { operation: 'transformPageObjects'; members: Member[] };
type Parameter<Op extends Selection['operation']> = Op extends 'transformPageObjects'
  ? 'pageTransform' : keyof Command<Op> & string;
type Choice = { edit: Selection & { documentId: string; revision: number; pageNumber?: number; pageId?: string }; required: string[] };
type Constraints =
  | { required: boolean; type: string; maxLength?: number; choices?: NonNullable<PdfFormFieldSnapshot['options']> }
  | { contentsLocked: boolean; flags: number }
  | { legalOffsets?: number[]; unit: 'UTF-16' }
  | { occurrenceId: string; scope: 'instance' }
  | { occurrenceId: string; independent: boolean; moveDenied?: 'not-isolated-path' };
type Hint = { actions: Choice[]; reason?: string; constraints?: Constraints; alternatives?: ReturnType<typeof nonNativeChoices> };
const handle = shape({ documentId: text, revision: finite, nodeId: text });
const offsets = list(finite);
const denied = (reason: string): Hint => ({reason, actions: []});

// Targets are hints for the editor, never an authorization decision. Do not
// create a staged revision or consume a new node ID while answering a read.
export function pdfEditHints(ast: Tree, scope: string, readOnly: boolean, fields: readonly PdfFormFieldSnapshot[]) {
  const identity = { documentId: ast.documentId, revision: ast.revision };
  const named = new Map<string, PdfFormFieldSnapshot | null>();
  if (scope === 'fields') for (const field of fields) {
    if (field.terminal && field.name) named.set(field.name, named.has(field.name) ? null : field);
  }
  return (entry: Fields): Hint => {
    if (readOnly) return denied('read-only');
    if (entry.reason === 'continued-stream') return denied('continued-stream');
    const pageNumber = Number(entry.page);
    const page = scope === 'fields' ? undefined : pdfPageAt(ast.pages, pageNumber);
    const base = page ? { ...identity, pageNumber, pageId: page.meta.nodeId } : identity;
    const choice = <T extends Selection>(selection: T, required: Parameter<T['operation']>[] = []): Choice =>
      ({ edit: { ...base, ...selection }, required });
    const transform = (member: Member) => choice({ operation: 'transformPageObjects', members: [member] }, ['pageTransform']);
    if (scope === 'fields') {
      if (entry.masked) return denied('sensitive-field');
      if (!entry.terminal) return denied('field-group');
      const field = typeof entry.name === 'string' ? named.get(entry.name) : undefined;
      if (!handle(entry.handle) || !field?.name) return denied('ambiguous-field');
      const flags = field.flags ?? 0;
      if (flags & 1) return denied('field-read-only');
      if (field.type !== 'Tx' && field.type !== 'Ch' && field.type !== 'Btn' || field.type === 'Btn' && flags & 65536)
        return denied('unsupported-field');
      return {
        actions: [choice({ operation: 'setFormFieldValue', fieldName: field.name, objectHandle: entry.handle }, ['value'])],
        constraints: { required: !!(flags & 2), type: field.type, ...optionalField('maxLength', field.maxLength),
          ...optionalField('choices', field.options) },
      };
    }
    if (!page) return denied('missing-page');
    if (scope === 'annotations') {
      const data = object(entry.annotation);
      if (!handle(entry.handle) || typeof data.id !== 'string' || !data.id || data.subtype === 'Widget')
        return denied('use-field-or-structure');
      const flags = Number(data.flags);
      if (flags & 64) return denied('annotation-read-only');
      if (flags & 128) return denied('annotation-locked');
      const anchor = { annotationId: data.id, objectHandle: entry.handle };
      const actions = [choice({ operation: 'setAnnotationFlags', ...anchor }, ['flags'])];
      if (isList(data.rect) && data.rect.length === 4) actions.push(choice({ operation: 'moveAnnotation', ...anchor }, ['x', 'y']));
      return { actions, constraints: { contentsLocked: !!(flags & 512), flags } };
    }
    if (scope === 'text' || scope === 'text-sources') {
      if (!pdfEditTargets.text(entry.editTarget)) {
        const reason = String(entry.reason ?? 'no-native-target');
        return { ...denied(reason), alternatives: nonNativeChoices(reason, base, entry.userRect) };
      }
      return {
        actions: [choice({ operation: 'replaceText', target: entry.editTarget }, ['text'])],
        constraints: { unit: 'UTF-16', ...optionalField('legalOffsets', offsets(entry.legalOffsets) ? entry.legalOffsets : undefined) },
      };
    }
    const item = object(entry.item);
    const source = object(item.source);
    const { occurrenceId } = entry;
    if (typeof occurrenceId !== 'string') return denied('no-native-target');
    if (source.formPath) {
      if (entry.type !== 'form') return denied('nested-form-content');
      if (!pdfEditTargets.nestedForm(source) || !source.formPath.calls.length) return denied('no-native-target');
      return { actions: [choice({ operation: 'transformFormInstance', target: source }, ['pageTransform'])],
        constraints: { occurrenceId, scope: 'instance' } };
    }
    try {
      if (entry.type === 'image') {
        const target = item.editTarget ?? item.replacementTarget;
        const imageName = item.name;
        if (typeof imageName !== 'string' || !pdfEditTargets.image(target)) return denied('no-image-instance');
        const actions = [choice({ operation: 'replaceImageOccurrence', imageName, target }, ['mimeType', 'dataBase64'])];
        if (item.editTarget) {
          if (!isImageTarget(target)) return denied('no-image-instance');
          const anchor = { imageName, target };
          validatePdfImageOccurrenceCommand(ast.model, page, { kind: 'pdf.deleteImage', pageNumber, ...anchor });
          actions.push(choice({ operation: 'deleteImage', ...anchor }), choice({ operation: 'setImageCrop', ...anchor }, ['left','right','top','bottom']),
            choice({ operation: 'setImageOpacity', ...anchor }, ['opacity']));
          if (item.editablePlacement) actions.push(choice({ operation: 'setImagePlacement', ...anchor }, ['x','y','width','height']),
            transform({ type: 'image', target }));
        }
        return { actions, constraints: { occurrenceId, scope: 'instance' } };
      }
      if (!source.nodeId) return denied('no-native-target');
      if (entry.type === 'path') {
        if (!pdfEditTargets.path(source)) return denied('no-native-target');
        const { independent, vertices } = inspectPdfVectorTarget(ast.model, { pageNumber, target: source });
        const actions = [choice({ operation: 'deleteVectorPath', target: source }),
          choice({ operation: 'setVectorOutline', target: source }, ['strokeColor','strokeWidth']),
          transform({ type: 'path', target: source })];
        if (vertices) actions.push(choice({ operation: 'setVectorVertices', target: source }, ['points']));
        if (independent) actions.push(choice({ operation: 'moveVectorShape', target: source }, ['dx','dy']));
        return { actions, constraints: { independent, occurrenceId, ...(!independent && { moveDenied: 'not-isolated-path' }) } };
      }
      if (entry.type === 'form') {
        if (!pdfEditTargets.form(source)) return denied('no-native-target');
        validatePdfFormInstanceTarget(ast.model, { pageNumber, target: source });
        return { actions: [choice({ operation: 'deleteFormInstance', target: source }), transform({ type: 'form', target: source })],
          constraints: { occurrenceId, scope: 'instance' } };
      }
    } catch {
      return denied('ambiguous-or-shared-source');
    }
    return denied('unsupported-object');
  };
}

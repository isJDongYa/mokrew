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
import { type FileAttachment, annotationRectangle } from './pdfAnnotationCommands.js';
import type { PdfDictValue, PdfRefValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from '../document/pdfDocumentModel.js';
import { pdfNameTreeTextKey } from './pdfNameTreeEditing.js';
import { pdfAuthoredContentDraft } from './pdfAuthoredContentDraft.js';
import { isPdfDict, isPdfName, isPdfRef, isPdfStream, objectKey } from '@mokrew/document/pdf/syntax/pdfValues';
import {
  decodePdfAttachmentBase64,
  validatePdfAttachmentContentType,
  validatePdfAttachmentDescription,
  validatePdfAttachmentFilename,
} from './pdfAttachmentEditing.js';
import { validatePdfTextString } from './pdfEditingValidation.js';

export const PDF_FILE_ATTACHMENT_ICON_NAMES = Object.freeze(['Graph', 'PushPin', 'Paperclip', 'Tag']);

export function validatePdfFileAttachmentAnnotationCommand(command: FileAttachment, { update = false } = {}) {
  const geometry = ['x', 'y', 'width', 'height'] as const;
  const hasGeometry = geometry.some((key) => command[key] !== undefined);
  if (!update || hasGeometry) {
    if (geometry.some((key) => !Number.isFinite(command[key]))) {
      throw new TypeError('PDF FileAttachment annotation geometry requires finite x, y, width, and height');
    }
    if ((command.width ?? 0) <= 0 || (command.height ?? 0) <= 0) {
      throw new RangeError('PDF FileAttachment annotation size must be positive');
    }
  }
  if (!update || command.filename !== undefined) validatePdfAttachmentFilename(command.filename);
  validatePdfAttachmentDescription(command.description);
  validatePdfAttachmentContentType(command.contentType);
  if (!update || command.dataBase64 !== undefined) decodePdfAttachmentBase64(command.dataBase64);
  if (!update || command.iconName !== undefined) {
    if (!command.iconName || !PDF_FILE_ATTACHMENT_ICON_NAMES.includes(command.iconName)) {
      throw new RangeError(`PDF FileAttachment annotation icon must be one of ${PDF_FILE_ATTACHMENT_ICON_NAMES.join(', ')}`);
    }
  }
  if (command.text !== undefined && command.text !== null) {
    if (typeof command.text !== 'string') throw new TypeError('PDF FileAttachment annotation text must be a string or null');
    validatePdfTextString(command.text);
  }
  if (update && !hasGeometry && !(['filename', 'description', 'contentType', 'dataBase64', 'iconName', 'text'] as const)
    .some((field) => command[field] !== undefined)) {
    throw new TypeError('PDF FileAttachment annotation update must change geometry, file, icon, or text');
  }
}

export function pdfFileAttachmentAnnotationStyle(command: FileAttachment, entries: Record<string, PdfValue> = {}) {
  const rect = annotationRectangle(command, entries.Rect, 'FileAttachment');
  const iconName = command.iconName ?? (isPdfName(entries.Name) ? entries.Name.value : 'PushPin');
  if (!PDF_FILE_ATTACHMENT_ICON_NAMES.includes(iconName)) {
    throw new Error(`PDF FileAttachment annotation has an unsupported icon: ${iconName}`);
  }
  return Object.freeze({ rect, iconName });
}

type Writer = {
  nextRef(): PdfRefValue;
  addObject(ref: PdfRefValue, value: PdfValue): void;
};
type Pending = ReadonlyMap<string, {value:PdfValue}>;

export function createPdfFileAttachmentFileSpec(command: FileAttachment & { filename: string; dataBase64: string }, { nextRef, addObject }: Writer) {
  const embeddedRef = nextRef();
  const bytes = decodePdfAttachmentBase64(command.dataBase64);
  addObject(embeddedRef, stream(bytes, {
    Type: name('EmbeddedFile'),
    ...(command.contentType ? { Subtype: name(command.contentType) } : {}),
    Params: dict({ Size: bytes.byteLength }),
  }));
  const filename=pdfNameTreeTextKey(command.filename);
  return dict({
    Type: name('Filespec'), F: filename, UF: filename,
    ...(command.description ? { Desc: pdfNameTreeTextKey(command.description) } : {}),
    EF: dict({ F: embeddedRef }),
  });
}

export function updatePdfFileAttachmentFileSpec({ model, objects, fileSpecValue, command, nextRef, addObject }: Writer & {
  model: PdfDocumentModel;
  objects: Pending;
  fileSpecValue: PdfValue | undefined;
  command: FileAttachment;
}) {
  const fileSpec = pendingDict(model, objects, fileSpecValue);
  if (!fileSpec) throw new Error('PDF FileAttachment annotation has no editable file specification');
  const entries: Record<string, PdfValue> = { ...fileSpec.entries, Type: name('Filespec') };
  if (command.filename !== undefined) {
    entries.F = pdfNameTreeTextKey(command.filename);
    entries.UF = entries.F;
  }
  if (command.description === null) delete entries.Desc;
  else if (command.description !== undefined) entries.Desc = pdfNameTreeTextKey(command.description);

  if (command.dataBase64 !== undefined || command.contentType !== undefined) {
    const ef = pendingDict(model, objects, entries.EF);
    const embeddedKey = firstEmbeddedFileKey(ef) ?? 'F';
    const embeddedValue = ef?.entries[embeddedKey];
    const embedded = pendingValue(model, objects, embeddedValue);
    const embeddedRef = isPdfRef(embeddedValue) ? embeddedValue : nextRef();
    const data = command.dataBase64 === undefined
      ? Buffer.from(isPdfStream(embedded) ? embedded.data : Buffer.alloc(0))
      : decodePdfAttachmentBase64(command.dataBase64);
    const streamEntries = isPdfStream(embedded) ? { ...embedded.dict.entries } : {};
    streamEntries.Type = name('EmbeddedFile');
    if (command.contentType === null) delete streamEntries.Subtype;
    else if (command.contentType !== undefined) streamEntries.Subtype = name(command.contentType);
    if (command.dataBase64 !== undefined) {
      delete streamEntries.Filter;
      delete streamEntries.DecodeParms;
      streamEntries.Params = dict({ Size: data.byteLength });
    }
    addObject(embeddedRef, stream(data, streamEntries));
    const efEntries = { ...(ef?.entries ?? {}), [embeddedKey]: embeddedRef };
    for (const alias of ['F', 'UF', 'DOS', 'Mac', 'Unix']) {
      if (alias !== embeddedKey && efEntries[alias] !== undefined) efEntries[alias] = embeddedRef;
    }
    entries.EF = dict(efEntries);
  }
  return dict(entries);
}

export function createPdfFileAttachmentAppearanceStream(style: ReturnType<typeof pdfFileAttachmentAnnotationStyle>) {
  const width = style.rect[2] - style.rect[0];
  const height = style.rect[3] - style.rect[1];
  const pad = Math.max(1, Math.min(width, height) * 0.16);
  const left = pad;
  const right = Math.max(left, width - pad);
  const bottom = pad;
  const top = Math.max(bottom, height - pad);
  const middle = (left + right) / 2;
  const commands = ['q', '0.15 0.32 0.72 RG', '1.8 w', '1 J', '1 j'];
  if (style.iconName === 'Tag') {
    commands.push(`${n(left)} ${n(bottom)} m`, `${n(right)} ${n(bottom)} l`, `${n(right)} ${n(top * 0.7)} l`, `${n(middle)} ${n(top)} l`, `${n(left)} ${n(top * 0.7)} l`, 'h', 'S');
  }
  else if (style.iconName === 'Graph') {
    commands.push(`${n(left)} ${n(bottom)} m`, `${n(left)} ${n(top)} l`, `${n(right)} ${n(top)} l`, 'S', `${n(left)} ${n(bottom)} m`, `${n(right)} ${n(bottom)} l`, 'S', `${n(left + (right - left) * 0.2)} ${n(bottom + (top - bottom) * 0.25)} m`, `${n(middle)} ${n(bottom + (top - bottom) * 0.7)} l`, `${n(right)} ${n(bottom + (top - bottom) * 0.4)} l`, 'S');
  }
  else if (style.iconName === 'PushPin') {
    commands.push(`${n(middle)} ${n(bottom)} m`, `${n(middle)} ${n(top * 0.65)} l`, 'S', `${n(left)} ${n(top * 0.65)} m`, `${n(right)} ${n(top * 0.65)} l`, `${n(right * 0.86)} ${n(top)} l`, `${n(left * 1.14)} ${n(top)} l`, 'h', 'S');
  }
  else {
    const inset = (right - left) * 0.24;
    commands.push(`${n(right - inset)} ${n(top)} m`, `${n(left + inset)} ${n(top)} l`, `${n(left)} ${n(top - inset)} l`, `${n(left)} ${n(bottom + inset)} l`, `${n(left + inset)} ${n(bottom)} l`, `${n(right - inset)} ${n(bottom)} l`, `${n(right)} ${n(bottom + inset)} l`, `${n(right)} ${n(top - inset)} l`, 'S');
  }
  commands.push('Q');
  return pdfAuthoredContentDraft(commands.join('\n'), {
    Type: name('XObject'), Subtype: name('Form'), FormType: 1,
    BBox: [0, 0, width, height], Resources: dict({}),
  });
}


function pendingValue(model: PdfDocumentModel, objects: Pending, value: PdfValue | undefined) {
  if (!isPdfRef(value)) return value;
  const key = objectKey(value.objectNumber, value.generationNumber);
  return objects.get(key)?.value ?? model.objects.get(key)?.value;
}

function pendingDict(model: PdfDocumentModel, objects: Pending, value: PdfValue | undefined) {
  const resolved = pendingValue(model, objects, value);
  return isPdfDict(resolved) ? resolved : null;
}

function firstEmbeddedFileKey(ef: PdfDictValue | null) {
  return ['UF', 'F', 'DOS', 'Mac', 'Unix'].find((key) => ef?.entries[key] !== undefined);
}

function n(value: number) { return Number.isInteger(value) ? String(value) : String(Number(value.toFixed(6))); }
function name(value: string) { return { kind: 'name' as const, value }; }
function dict(entries: Record<string, PdfValue>): PdfDictValue { return { kind: 'dict' as const, entries }; }
function stream(data: Buffer<ArrayBuffer>, entries: Record<string, PdfValue>) { return { kind: 'stream' as const, dict: dict(entries), data }; }

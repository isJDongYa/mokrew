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
import { isList } from '@mokrew/contracts/field-values';
import type { DocumentFields } from '@mokrew/contracts/document-engine';
import type { WordPageMap } from '@mokrew/docx-shared/pagination';
import type { WordCommand } from './engine/docxRuntime/wordTypes.js';
import type { WordReferenceSource } from './engine/docxRuntime/editor/wordLinkedEdits.js';
import type { WordMailMergeExportRequest } from './engine/docxRuntime/wordMailMergeOutput.js';
import type { WordMailMergeOptions } from './engine/docxRuntime/wordMailMergeRuntime.js';

type Session = ReturnType<typeof import('./engine/docxRuntime/session.js').createDocxDocumentSession>;
type Composition = Parameters<Session['composePages']>[0];
type Compression = Parameters<Session['compressCopy']>[0];

export function isRecord(value: unknown): value is DocumentFields {
  return value !== null && typeof value === 'object' && !isList(value);
}

export function isPublisher(value: unknown): value is (bytes: Uint8Array) => void {
  return typeof value === 'function';
}

function list(value: unknown): value is unknown[] {
  return isList(value);
}

function strings(value: unknown): value is string[] {
  return list(value) && value.every(item => typeof item === 'string');
}

const optionalText = (value: unknown) => value === undefined || typeof value === 'string';
const optionalNumber = (value: unknown) => value === undefined || typeof value === 'number';
const optionalFlag = (value: unknown) => value === undefined || typeof value === 'boolean';

export function isCompression(input: DocumentFields): input is Compression {
  return typeof input.whole === 'boolean' && typeof input.discard === 'boolean'
    && (input.publish === undefined || isPublisher(input.publish))
    && list(input.pictures) && input.pictures.every(item => isRecord(item)
      && typeof item.drawingId === 'string' && typeof item.base64 === 'string'
      && (item.mimeType === 'image/png' || item.mimeType === 'image/jpeg'));
}

export function isComposition(input: DocumentFields): input is Composition {
  const endpoint = (value: unknown) => value === undefined || isRecord(value)
    && typeof value.id === 'string' && optionalNumber(value.offset);
  return isPublisher(input.publish)
    && (input.range === undefined || isRecord(input.range) && endpoint(input.range.first) && endpoint(input.range.stopBefore))
    && list(input.additional) && input.additional.every(item => isRecord(item)
      && typeof item.name === 'string' && Buffer.isBuffer(item.bytes));
}

export function mergeOptions(input: DocumentFields): input is WordMailMergeOptions {
  return optionalText(input.locale) && optionalNumber(input.index) && optionalNumber(input.sequence)
    && (input.rows === undefined || list(input.rows) && input.rows.every(row => typeof row === 'number'))
    && (input.fillInAnswers === undefined || isRecord(input.fillInAnswers) && Object.values(input.fillInAnswers).every(strings));
}

export function mergeExport(input: DocumentFields): input is WordMailMergeExportRequest {
  return optionalFlag(input.report) && optionalText(input.subject) && optionalText(input.sender)
    && (input.existingNames === undefined || strings(input.existingNames))
    && (input.emitDocument === undefined || typeof input.emitDocument === 'function')
    && (input.onProgress === undefined || typeof input.onProgress === 'function')
    && (input.destination === 'combined' || input.destination === 'separate' || input.destination === 'email'
      || input.destination === 'envelope' || input.destination === 'print')
    && mergeOptions(input);
}

export function referenceSource(input: DocumentFields): input is WordReferenceSource {
  return typeof input.sourceName === 'string' && typeof input.base64 === 'string'
    && optionalText(input.sourceAddress) && optionalText(input.sourceSha256) && optionalText(input.expectedInstruction)
    && optionalText(input.fieldId) && optionalText(input.relationshipId);
}

function pagePosition(value: unknown) {
  return isRecord(value) && typeof value.label === 'string' && typeof value.section === 'number'
    && typeof value.sectionPages === 'number' && optionalNumber(value.physical);
}

function pageMap(value: unknown): value is WordPageMap {
  return isRecord(value) && typeof value.count === 'number' && isRecord(value.paragraphs)
    && Object.values(value.paragraphs).every(pagePosition)
    && (value.fields === undefined || isRecord(value.fields) && Object.values(value.fields).every(pagePosition))
    && (value.fragments === undefined || isRecord(value.fragments) && Object.values(value.fragments).every(items =>
      list(items) && items.every(item => isRecord(item) && pagePosition(item)
        && typeof item.start === 'number' && typeof item.end === 'number' && typeof item.physical === 'number')));
}

function contentsOptions(value: unknown) {
  if (value === undefined) return true;
  return isRecord(value) && optionalText(value.caption) && optionalText(value.entryId) && optionalFlag(value.styleOnly)
    && optionalFlag(value.hyperlinks) && optionalFlag(value.pages) && optionalFlag(value.alignRight) && optionalText(value.leader)
    && (value.styles === undefined || list(value.styles) && value.styles.every(item => isRecord(item)
      && typeof item.styleId === 'string' && typeof item.level === 'number'));
}

function headingContents(value: DocumentFields) {
  return optionalText(value.afterParagraphId) && optionalText(value.tableId) && optionalNumber(value.depth)
    && optionalFlag(value.manual) && optionalText(value.contentsPage) && optionalText(value.language)
    && optionalFlag(value.before) && optionalText(value.scope) && contentsOptions(value.contentsOptions)
    && (value.referencePagination === undefined || pageMap(value.referencePagination));
}

type LayoutEdit = WordCommand<'word.refreshFields'|'word.insertHeadingContents'|'word.updateHeadingContents'|'word.refreshReferencedContents'>;
type LayoutBatch = { kind: 'document.batch'; commands: [WordCommand<'word.splitAtSelection'>, WordCommand<'word.insertHeadingContents'>] };

// A layout preview can either refresh a field or split at the caret and add a TOC.
// Only those two operations may be submitted together by the projection bridge.
export function layoutEdit(value: unknown): value is LayoutEdit | LayoutBatch {
  if (!isRecord(value) || !optionalText(value.revisionAuthor) || !optionalText(value.revisionDate)
    || value.pagination !== undefined && !pageMap(value.pagination)) return false;
  switch (value.kind) {
    case 'word.refreshFields':
      return (value.fieldIds === undefined || strings(value.fieldIds))
        && (value.changedParagraphIds === undefined || strings(value.changedParagraphIds))
        && optionalText(value.locale) && optionalText(value.timeZone) && optionalText(value.now) && optionalFlag(value.report);
    case 'word.insertHeadingContents':
    case 'word.updateHeadingContents':
      return headingContents(value);
    case 'word.refreshReferencedContents':
      return headingContents(value) && value.referencePagination !== undefined && optionalText(value.resultFieldId) && referenceSource(value);
    case 'document.batch': {
      if (!list(value.commands) || value.commands.length !== 2) return false;
      const [split, contents] = value.commands;
      return isRecord(split) && split.kind === 'word.splitAtSelection' && typeof split.paragraphId === 'string'
        && typeof split.startOffset === 'number' && split.startOffset === split.endOffset
        && optionalNumber(split.expectedLength) && optionalText(split.expectedText) && optionalText(split.endParagraphId)
        && optionalText(split.newParagraphId) && optionalText(split.nextParagraphStyle) && optionalText(split.beforeInlinePictureId)
        && optionalFlag(split.followNextStyle) && optionalText(split.revisionAuthor) && optionalText(split.revisionDate)
        && isRecord(contents) && contents.kind === 'word.insertHeadingContents' && layoutEdit(contents);
    }
    default:
      return false;
  }
}

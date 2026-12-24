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
import { optionalField, isList } from '@mokrew/contracts/field-values';
import type { WordDocumentEditCommand, WordSessionSnapshot } from './wordTypes.js';
import type { OoxmlArchiveEntries } from '@mokrew/document/opc/ooxml/index';
import { basename, extname } from 'node:path';
import { compileDocxArchive } from './compiler/package.js';
import { bindDerivedPlan, fieldEditPlan } from './editor/derivedPlan.js';
import { editDocxParts } from './editor/transaction.js';
import { parseDocxDocumentAst } from './parser/document.js';
import { projectDocxDocumentAst } from './render/projection.js';
import { validatedWordFieldAnswer } from './wordInteractiveFields.js';
import { evaluateWordFieldResults } from './wordFieldEvaluation.js';
import { wordMailMergeRows, wordMergeOpcodes, type WordMergeRequest } from './wordMailMergeRules.js';

export type WordMailMergeOptions = WordMergeRequest & { locale?: string; fillInAnswers?: Record<string, string[]> };
export type WordMergeRecord = ReturnType<typeof materializeWordMailMergeRecord>;

export function wordMailMergeSelection(ast: WordSessionSnapshot, request: WordMailMergeOptions) {
  const source = ast.word.mailMergeSource;
  if (source?.kind !== 'table') throw new Error('Select an available DOCX mail merge source');
  const rows = wordMailMergeRows(source, request.rows);
  return { source, rows };
}

// Answers are scoped to a single output job and indexed in recipient selection order.
// Validate them against this AST before computing any dependent field or writing a copy.
function answersForRecord(ast: WordSessionSnapshot, supplied: WordMailMergeOptions['fillInAnswers'], count: number, index: number) {
  const answers = new Map<string, string>();
  if (supplied === undefined) return answers;
  if (!supplied || typeof supplied !== 'object' || isList(supplied))
    throw new TypeError('Invalid DOCX mail merge answers');
  for (const field of ast.word.fields) {
    const prompt = field.interactive;
    if (field.sourcePartPath !== ast.container.documentPart || prompt?.kind !== 'fill' ||
        field.locked || field.hiddenByParent || field.preserveReason || field.nestedFieldIds?.length) continue;
    const values = supplied[field.id];
    if (!Object.hasOwn(supplied,field.id) || !isList(values) || values.length !== (prompt.once ? 1 : count))
      throw new Error('Missing or inconsistent DOCX mail merge answers');
    const value = values[prompt.once ? 0 : index];
    answers.set(field.id,validatedWordFieldAnswer(value,prompt.defaultValue ?? field.result));
  }
  if (answers.size !== Object.keys(supplied).length) throw new Error('Unknown or locked DOCX mail merge prompt');
  return answers;
}

function relevantFields(ast: WordSessionSnapshot, answers: ReadonlyMap<string, string>) {
  const fields = ast.word.fields.filter(field => field.sourcePartPath === ast.container.documentPart);
  const active = new Set(fields.filter(field => wordMergeOpcodes.has(field.instruction.trim().split(/\s/u, 1)[0]?.toUpperCase() ?? ""))
    .map(field => field.id));
  for (const id of answers.keys()) active.add(id);
  for (const field of fields) {
    if (field.instructionSegments?.some(segment => typeof segment !== 'string' && active.has(segment.fieldId))) active.add(field.id);
  }
  return fields.filter(field => active.has(field.id));
}

export function materializeWordMailMergeRecord(ast: WordSessionSnapshot, entries: OoxmlArchiveEntries, filePath: string, request: WordMailMergeOptions, clock: { now(): Date } | undefined) {
  const { source, rows } = wordMailMergeSelection(ast, request);
  const index = request.index ?? 0;
  const selected = rows[index];
  if (!Number.isSafeInteger(index) || selected === undefined) throw new Error('Choose a DOCX mail merge recipient');
  const mergeAnswers = answersForRecord(ast, request.fillInAnswers, rows.length, index);
  const fields = relevantFields(ast, mergeAnswers);
  if (!fields.length) throw new Error('The DOCX document does not contain mail merge fields');
  const result = evaluateWordFieldResults(ast, {
    fieldIds: fields.map(field => field.id), mergeAnswers,
    mailMerge: { rows, index, ...optionalField('sequence', request.sequence) },
    ...optionalField('locale', request.locale),
  });
  const edits = result.writes.map(({ paragraphId, ordinal, instruction, result, dirty }) => ({
    paragraphId, ordinal, instruction, changes: { result, dirty },
  }));
  const materialized = edits.length
    ? editMergeSnapshot(ast, entries, filePath, fieldEditPlan(ast, edits), clock)
    : { ast, entries };
  const unresolved = new Set(result.unresolved);
  return {
    ...materialized, fields, unresolved,
    merge: { index, record: selected, count: rows.length, skipped: result.skipped === true,
      values: Object.fromEntries(source.columns.map((name, indexInRow) => [name, source.records[selected]?.[indexInRow]])),
      ...(result.unresolved.length ? { unresolvedFields: result.unresolved } : {}),
    },
  };
}

export function projectWordMailMergeRecord(ast: WordSessionSnapshot, entries: OoxmlArchiveEntries, filePath: string, request: WordMailMergeOptions, clock: { now(): Date } | undefined, resourceUrlBuilder: Parameters<typeof projectDocxDocumentAst>[2]) {
  const record = materializeWordMailMergeRecord(ast, entries, filePath, request, clock);
  return { ...projectDocxDocumentAst(record.ast, filePath, resourceUrlBuilder), mailMergePreview: record.merge };
}

export function wordMergeFileName(filePath: string, suffix: string) {
  const extension = extname(filePath);
  const title = basename(filePath, extension).replace(/[^a-z0-9\p{L}._-]/giu, '_').slice(0, 128) || 'Word';
  return title + '-' + suffix + extension;
}

export function* individualWordMergeFiles(ast: WordSessionSnapshot, entries: OoxmlArchiveEntries, filePath: string, request: WordMailMergeOptions, clock: { now(): Date } | undefined, signal: AbortSignal) {
  const { rows } = wordMailMergeSelection(ast, request);
  if (!rows.length || rows.length > 1000) throw new Error('Choose between 1 and 1,000 DOCX mail merge recipients per export');
  let sequence = 1;
  let produced = 0;
  for (let index = 0; index < rows.length; index++) {
    signal?.throwIfAborted();
    const record = materializeWordMailMergeRecord(ast, entries, filePath, { ...request, rows, index, sequence }, clock);
    if (record.merge.skipped) continue;
    const unresolved = [...record.unresolved].filter(id => record.fields.find(field => field.id === id)?.locked !== true);
    if (unresolved.length) throw new Error('The DOCX mail merge contains unmapped or unsupported fields');
    yield record;
    produced++;
    sequence++;
  }
  if (!produced) throw new Error('No selected DOCX recipients produced mail merge output');
}

export function flattenWordMailMergeRecord(record: WordMergeRecord, filePath: string, clock: { now(): Date } | undefined) {
  const fieldSet = new Set(record.fields.map(field => field.id));
  const edits = record.ast.word.fields.filter(field => fieldSet.has(field.id) && !field.hiddenByParent)
    .map(field => ({ paragraphId: field.paragraphId, ordinal: field.ordinal, instruction: field.instruction, result: field.result }));
  const plan = bindDerivedPlan(record.ast, { kind: 'word.flattenMailMergeFields', edits: Object.freeze(edits.map(edit => Object.freeze(edit))) });
  return editMergeSnapshot(record.ast, record.entries, filePath, plan, clock);
}

export function documentBytesAfterMerge(record: WordMergeRecord, filePath: string, clock: { now(): Date } | undefined) {
  const flattened = flattenWordMailMergeRecord(record, filePath, clock);
  return { name: wordMergeFileName(filePath, 'recipient-' + (record.merge.record + 1)),
    bytes: compileDocxArchive(flattened.ast, flattened.entries) };
}

function editMergeSnapshot(ast: WordSessionSnapshot, entries: OoxmlArchiveEntries, filePath: string, command: WordDocumentEditCommand, clock: { now(): Date } | undefined) {
  const next = editDocxParts(ast, entries, command, clock);
  return next.changedParts.length ? {
    entries: next.entries, ast: parseDocxDocumentAst(next.entries, filePath,
      { xmlParts: next.xmlParts, source: ast, embeddedWorkbooks: next.embeddedWorkbooks }),
  }
    : { entries, ast };
}

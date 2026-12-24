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
import { freezeDocxTree } from '../ast/documentAst.js';
import { docxPaginationVersion } from '../ast/layout.js';
import type { DocxReadAst } from '../ast/agentView.js';

// An unchanged field instruction, paragraph ID or row number does not prove that its
// dependencies stayed the same. A plan belongs only to its frozen source AST.
// The binding is neither serialized nor a strong reference to the document.
const plans = new WeakMap<object, WeakSet<object>>();

const contentsVersions = new WeakMap<object, string | undefined>();
const references = [
  'word.writeHeadingContents', 'word.writeCaption', 'word.writeCaptionReference',
  'word.applyBibliographyStyle', 'word.writeDatabaseCache', 'word.writeLinkedFieldCache',
] as const;
const referencePlans: ReadonlySet<string> = new Set(references);

type DerivedKind = typeof references[number] | 'word.applyFieldEdits' | 'word.applyListEdits' | 'word.writeMailMergeRecipientRules' | 'word.flattenMailMergeFields' | 'word.extractPages' | 'word.appendPages';

export function bindDerivedPlan<T extends { kind: DerivedKind }>(ast: object, command: T) {
  let current = plans.get(ast);
  if (!current) plans.set(ast, current = new WeakSet<object>());
  if (referencePlans.has(command.kind)) freezeDocxTree(command);
  if (command.kind === 'word.writeHeadingContents') contentsVersions.set(command, docxPaginationVersion(ast as DocxReadAst));
  current.add(command);
  return Object.freeze(command);
}

export function fieldEditPlan<T extends { changes?: object }>(ast: object, edits: readonly T[], reference?: import('../wordCommandInputs.js').WordFieldCache) {
  if (reference) freezeDocxTree(reference);
  return bindDerivedPlan(ast, {
    kind: 'word.applyFieldEdits',
    ...(reference ? {reference} : {}),
    edits: Object.freeze(edits.map(edit => Object.freeze({
      ...edit, ...(edit.changes && { changes: Object.freeze({ ...edit.changes }) }),
    }))),
  });
}

export function checkDerivedPlan(ast: object, command: { kind: string }) {
  if (referencePlans.has(command.kind)) {
    if (!plans.get(ast)?.has(command)) throw new Error('DOCX reference plan is stale or invalid. Refresh the current source.');
    if (command.kind === 'word.writeHeadingContents' && contentsVersions.get(command) !== docxPaginationVersion(ast as DocxReadAst)) {
      throw new Error('DOCX contents plan has stale pagination. Paginate the document again.');
    }
    return;
  }
  if (command.kind !== 'word.applyFieldEdits' && command.kind !== 'word.applyListEdits' && command.kind !== 'word.writeMailMergeRecipientRules'
      && command.kind !== 'word.flattenMailMergeFields' && command.kind !== 'word.extractPages' && command.kind !== 'word.appendPages') return;
  if (plans.get(ast)?.has(command)) return;
  if (command.kind === 'word.extractPages' || command.kind === 'word.appendPages') throw new Error('DOCX page selection is stale. Reopen the output dialog.');
  if (command.kind === 'word.applyListEdits') throw new Error('DOCX list edit plan is stale or invalid. Select the current list again.');
  if (command.kind === 'word.applyFieldEdits') throw new Error('DOCX field edit plan is stale or invalid. Refresh fields again.');
  throw new Error('DOCX mail merge plan is stale or invalid. Select recipients from the current data source.');
}

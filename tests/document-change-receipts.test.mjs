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
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { wordChange, workbookChange, presentationChange, pdfChange, readPdfOrigin } from '../dist/tree/node_modules/@mokrew/growth.documents/dist/document-changes.js';

test('word typing receipts preserve positions and only show the inline paragraph to the editor', () => {
  const positionChanges = [{ kind: 'split', paragraphId: 'p', start: 4, end: 4, inserted: 0, nextParagraphId: 'q' }];
  const paragraphUpdate = { path: [0, 'rows', 1], paragraph: { id: 'q' } };
  const change = { historyMerged: false, positionChanges, typingGroup: 'input' };
  const result = { ...change, paragraphUpdate, inverse: { text: 'private' }, diagnostics: [{ reason: 'layout' }] };
  assert.deepEqual(wordChange(result, true), { ...change, warnings: result.diagnostics });
  assert.deepEqual(wordChange(result, false), { ...change, warnings: result.diagnostics, paragraphUpdate });
  assert.equal(wordChange({ ...result, positionChanges: [{ kind: 'split', start: '4' }] }, false), undefined);
});

test('slide receipts count a node once and omit private edit details', () => {
  const change = { kind: 'update', nodeId: 'second', field: 'title' };
  const receipt = presentationChange({ changed: true, changedNodeIds: ['first', 'second'],
    structuralChanges: [{ ...change, before: 'private', after: 'updated' }], affectedSlideIds: ['slide'],
    resourceChanges: { added: [], removed: ['image'] }, transactionId: 'transaction', replayCommand: {} }, 5);
  assert.deepEqual(receipt, { changed: true, baseRevision: 5, revision: 6, changedNodeIds: ['first', 'second'],
    changes: [change], affectedSlideIds: ['slide'], resourceChanges: { added: [], removed: ['image'] }, transactionId: 'transaction' });
  assert.equal(presentationChange({ changed: false }, 5).revision, 5);
});

test('workbook history keeps zero positions and calculation status', () => {
  const summary = { changed: true, partCount: 1, nodeCount: 1, nodes: ['A1'], parts: ['sheet1.xml'],
    referenceCount: 0, truncated: false };
  const status = 'calculation-pending';
  assert.deepEqual(workbookChange({ summary, status, revision: 0 }, 3), { ...summary, status, historyPosition: 0 });
  assert.deepEqual(workbookChange({ summary, status }, 3), { ...summary, status, historyPosition: 3 });
});

test('PDF output and edit receipts keep the AST identity and removed page relationships', () => {
  const ast = { documentId: 'pdf', revision: 2, pageCount: 1 };
  assert.equal(readPdfOrigin(ast), ast);
  assert.throws(() => readPdfOrigin({ ...ast, revision: '2' }), TypeError);
  const publicChange = { documentId: 'pdf', changed: true, previousRevision: 1, revision: 2,
    changes: [{ kind: 'delete', nodeId: 'removed' }], changedNodeIds: ['removed'],
    affectedPages: [{ pageId: 'page', before: 2 }], pageRelations: [{ kind: 'delete', from: { page: 2 } }] };
  assert.deepEqual(pdfChange({ ...publicChange, rollback: () => true, replayCommand: {} }), publicChange);
});

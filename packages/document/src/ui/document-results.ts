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
import { choice, either, finite, flag, isObject, list, nullable, optional, reader, shape, strings, text } from '@mokrew/contracts/response-checks';
import { isJsonValue } from '@mokrew/contracts/json-values';

export const readDownload = reader(shape({id: text}), 'document.download');

export const readVersions = reader(shape({
  content: shape({
    source: shape({
      kind: choice('file', 'resource'), name: text, path: optional(text), resourceId: optional(text),
      version: text,
    }),
    disk: either(
      shape({state: choice('available'), file: shape({version: text, size: finite, modifiedAt: optional(text)})}),
      shape({state: choice('resource', 'missing', 'unreadable')}),
    ),
    backup: optional(shape({version: text, size: finite, modifiedAt: optional(text)})),
    loadedVersion: text, revision: finite, dirty: flag, conflict: flag,
  }),
}), 'document.preview');
export const readDocumentAsset = reader(shape({mime: text, base64: text}), 'document.resource');
export const readImportedResource = reader(shape({id: text, file: text}), 'resource.import');
const selectionPoint = shape({paragraphId: text, offset: finite, fragmentEnd: optional(flag), repeatedOnPage: optional(finite)});
const selectionRange = shape({start: selectionPoint, end: selectionPoint, backward: optional(flag)});
const historyPoint = shape({
  paragraphId: text, offset: finite,
  inlinePicture: optional(shape({id: text, side: choice('before', 'after')})),
  fragmentEnd: optional(flag), repeatedOnPage: optional(finite),
});

export const viewFields = {
  revision: finite, path: optional(text), name: text, version: text,
  format: choice('xlsx', 'pptx', 'docx', 'pdf'), mode: choice('edit', 'read'), id: text,
  workspaceId: optional(text), cursor: finite, resourceId: optional(text), lineage: optional(strings),
  schema: choice(1), shared: optional(choice(true)),
  recoveryBase: optional(text), pdfInstance: optional(text),
  pdfCertificateSession: optional(choice(true)), pdfEditorOwner: optional(text),
  pdfTransactions: optional(list(nullable(shape({
    actor: choice('agent', 'user'), operations: strings, revision: finite,
    request: optional(shape({id: text, digest: text})),
    replay: optional(shape({
      version: choice(1), digest: text,
      resources: optional(list(shape({operation: finite, field: choice('dataBase64', 'fontBase64'), sha256: text}))),
    })),
  })))),
  sessionId: optional(text), homeWorkspaceId: optional(text),
  docxSelections: optional(list(shape({before: optional(selectionRange), after: optional(selectionRange)}))),
  docxRecovery: optional(shape({source: optional(text), parts: list(shape({part: text, detail: text, retained: choice(true)}))})),
  xlsxJournal: optional(shape({version: choice(1), digest: text, baseline: optional(text)})),
  xlsxAudit: optional(list(shape({
    revision: finite, actor: choice('agent', 'human'), kind: text, time: text, approved: flag,
    nodes: finite, parts: finite,
  }))),
  protectedHistory: optional(shape({credential: text, length: finite})), cleanCursor: finite,
  pdfXrefCompanions: optional(list(shape({id: text, name: text, path: text, hash: text}))), dirty: flag,
  canUndo: flag, canRedo: flag, sourceState: optional(choice('missing', 'changed')),
  astRevision: optional(finite), clipboardVersion: optional(text),
  peerChanges: optional(shape({drafts: finite, saved: flag})),
};

export const isView = shape(viewFields);
export const readView = reader(isView, 'document view');
export const readViewPreview = reader(shape({document: isView, content: isObject}), 'document.preview');

export const readPositionChanges = reader(shape({ ...viewFields, wordPositionChanges: optional(list(shape({
  kind: choice('text', 'join', 'split'), paragraphId: text, start: finite, end: finite, inserted: finite,
  nextParagraphId: optional(text),
}))) }), 'document.status');

export const readChange = reader(shape({ ...viewFields, change: optional(shape({
  historyMerged: optional(flag),
  selection: optional(shape({
    start: historyPoint, end: historyPoint, backward: optional(flag), additive: optional(flag),
    collected: optional(list(shape({start: historyPoint, end: historyPoint, backward: optional(flag), active: flag}))),
  })),
  documentId: optional(text), baseRevision: optional(finite), revision: optional(finite),
  paragraphUpdate: optional(isJsonValue),
})) }), 'document change');

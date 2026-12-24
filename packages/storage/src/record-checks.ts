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
import { conversationEvidenceVersion } from '@mokrew/contracts/diagnostics';
import type { Resource, State } from '@mokrew/contracts/schema';
import { programKinds, type ProgramDefaults } from '@mokrew/contracts/programs';
import { isAccountProfile, isModelSelection, isStoredProvider, isWorkspace } from '@mokrew/contracts/action-results';
import { isJsonValue } from '@mokrew/contracts/json-values';
import { type Check, type Checks, choice, finite, flag, isObject, list, nullable, optional, shape, strings, text, valuesOf } from '@mokrew/contracts/response-checks';

const stringField = optional(text), numberField = optional(finite), trueField = optional(choice(true));
type Item<K extends keyof State> = NonNullable<State[K]> extends (infer T)[] ? T : never;
type AppRecord = Omit<State, 'sessions' | 'receipts' | 'effects' | 'drafts' | 'approvals' | 'documents'
  | 'workbench' | 'resources' | 'settings'> & { optional: { approvals: boolean; documents: boolean; workbench: boolean } };

export function storedRecord<T extends object>(fields: Checks<T>): Check<T> {
  const check = shape<T>(fields);
  return (value): value is T => check(value) && Object.keys(value).every(key => Object.hasOwn(fields, key));
}

const mcpServer = storedRecord<Item<'mcpServers'>>({
  id: text, transport: choice('stdio', 'http', 'sse'), revision: text, title: stringField,
  version: choice('auto', '2026-07-28', '2025-11-25', '2025-06-18', '2025-03-26', '2024-11-05'),
  url: stringField, command: stringField, args: optional(strings), cwd: stringField,
  environment: optional(valuesOf(text)), headers: optional(valuesOf(text)), secret: stringField,
  oauthRef: stringField, oauthClientId: stringField, oauth: optional(flag), enabled: flag,
  startApproved: flag, timeout: numberField, includeTools: optional(strings),
  excludeTools: optional(strings), readOnlyTools: optional(strings),
});
const identity = shape({ tree: text, boot: text, key: text });
const peerReceipt = shape({
  signature: text, body: shape({ transcript: text, identity, bond: text, generation: finite }),
});
const peerAgreement = shape<Item<'peerAgreements'>>({
  terms: shape({
    id: text, invitation: text, consumer: identity, provider: identity, expires: finite, offer: text,
    trait: shape({
      id: text, version: finite, interaction: choice('call', 'stream', 'mixed'), operations: strings,
      schema: stringField, key: stringField, contract: optional(isObject),
    }),
  }),
  local: peerReceipt, remote: optional(peerReceipt),
});
const queryName = (value: unknown): value is Item<'peers'>['capabilities'][number] =>
  value === 'status' || value === 'sessions' || text(value) && value.startsWith('growth.');
const peer = { id: text, tree: text, capabilities: list(queryName), expires: finite, secret: text };
const isProgramKind = choice(...programKinds);
function programDefaults(value: unknown): value is ProgramDefaults {
  return isObject(value) && Object.entries(value).every(([kind, path]) => isProgramKind(kind) && text(path));
}
export const isAppRecord = storedRecord<AppRecord>({
  version: choice(1), revision: finite, treeId: text, workspaces: list(isWorkspace), providers: list(isStoredProvider),
  optional: shape({ approvals: flag, documents: flag, workbench: flag }),
  mediaModels: optional(shape({ image: optional(isModelSelection), audio: optional(isModelSelection) })),
  account: optional(shape({
    origin: text, credential: text, profile: isAccountProfile,
    avatar: optional(shape({ mime: choice('image/png', 'image/jpeg', 'image/webp'), data: text })),
  })),
  conversationEvidenceVersion: choice(conversationEvidenceVersion),
  environment: optional(storedRecord({
    revision: finite, registrations: list(shape({ kind: isProgramKind, path: text })),
    defaults: programDefaults, workspaces: valuesOf(programDefaults),
  })),
  mcpServers: optional(list(mcpServer)), peers: optional(list(shape({ ...peer, url: text, key: stringField, agreement: optional(peerAgreement) }))),
  invitations: optional(list(shape({ ...peer, issuedTo: text }))), peerIdentity: optional(shape({ key: text, secret: text })),
  peerAgreements: optional(list(peerAgreement)), configReceipts: optional(list(shape({ id: text, value: isJsonValue }))),
  fileMoves: optional(list(shape({ revision: finite, from: text, to: text }))),
  pdfSigningCertificates: optional(list(shape({
    fingerprint: text, subject: text, issuer: text, validFrom: text, validUntil: text, algorithm: choice('RSA', 'EC'),
    id: text, label: text, removalPending: trueField, credential: text, deleting: trueField,
  }))),
  defaultWorkspace: optional(shape({ id: text, directory: text })), selectedWorkspaceId: stringField,
  workspaceAliases: optional(valuesOf(text)), activeProviderId: stringField, defaultModel: optional(isModelSelection),
});

export const isResource = shape<Resource>({
  id: text, name: text, mime: text, file: text, size: numberField, mediaOrigin: optional(choice('generated', 'observation', 'reference')),
  duration: numberField, sourcePath: stringField, workspaceId: stringField, sessionId: stringField,
});

const wordPoint = shape({ paragraphId: text, offset: finite, fragmentEnd: optional(flag), repeatedOnPage: numberField });
const wordRange = shape({ start: wordPoint, end: wordPoint, backward: optional(flag) });
const pdfTransaction = shape({
  actor: choice('agent', 'user'), operations: strings, revision: finite, request: optional(shape({ id: text, digest: text })),
  replay: optional(shape({
    version: choice(1), digest: text,
    resources: optional(list(shape({ operation: finite, field: choice('dataBase64', 'fontBase64'), sha256: text }))),
  })),
});
export const isDocumentEntry = shape<Item<'documents'>>({
  lineage: optional(strings), id: text, schema: choice(1), path: stringField, shared: trueField,
  recoveryBase: stringField, pdfInstance: stringField, pdfCertificateSession: trueField, pdfEditorOwner: stringField,
  pdfTransactions: optional(list(nullable(pdfTransaction))), sessionId: stringField, homeWorkspaceId: stringField,
  workspaceId: stringField, resourceId: stringField, name: text, format: choice('docx', 'xlsx', 'pptx', 'pdf'), version: text,
  history: list(isObject), docxSelections: optional(list(shape({ before: optional(wordRange), after: optional(wordRange) }))),
  docxRecovery: optional(shape({ source: stringField, parts: list(shape({ part: text, detail: text, retained: choice(true) })) })),
  xlsxJournal: optional(shape({ version: choice(1), digest: text, baseline: stringField })),
  xlsxAudit: optional(list(shape({
    revision: finite, actor: choice('agent', 'human'), kind: text, time: text, approved: flag, nodes: finite, parts: finite,
  }))),
  protectedHistory: optional(shape({ credential: text, length: finite })), cursor: finite, cleanCursor: finite,
  revision: finite, mode: choice('read', 'edit'), peerDiskVersion: stringField, password: stringField, modifyPasswordCredential: stringField,
  pdfXrefCompanions: optional(list(shape({ id: text, name: text, path: text, hash: text }))),
  pending: optional(storedRecord<NonNullable<Item<'documents'>['pending']>>({
    saveId: stringField, node: stringField, revision: numberField, hash: text, path: text, cursor: finite,
    wordBackup: stringField, staging: optional(shape({ id: text, dev: finite, ino: finite })),
  })),
});

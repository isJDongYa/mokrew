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
import type {
  ApprovalRule, ApprovalTarget, AssistantStep, Input, MediaBlock, ModelSelection, Session, SessionGoal,
  Step, SupplementStep, ToolCall, Turn,
} from './schema.js';
import { entryNames } from './entries.js';
import { isAccountMethods, type AccountStatus } from './account.js';
import { finite, isObject, strings } from './field-values.js';
import { isJsonValue, isToolResult, type JsonValue } from './json-values.js';
import type { ProviderCatalog } from './model-providers.js';
import type { PathListing } from './paths.js';
import type { ConversationReference, OfficeAnchor } from './references.js';
import type { RuntimeConnection, ServerAddress } from './server.js';
import { protocols } from './schema.js';
import type {
  Draft, MediaCapabilities, Model, Provider, Receipt, Template, WorkbenchRecord, Workspace,
} from './schema.js';
import { choice, flag, list, nullable, optional, reader, shape, text, valuesOf } from './response-checks.js';

const stringField = optional(text), numberField = optional(finite), flagField = optional(flag);

interface ActionReply { result?: JsonValue; error?: string; code?: string; fileName?: string }
export const readActionReply = reader(shape<ActionReply>({
  result: optional(isJsonValue), error: stringField, code: stringField, fileName: stringField,
}), '运行端响应');

export const readServerAddress = reader(shape<ServerAddress>({ pid: finite, socket: text, url: stringField }), '运行端地址');
export const readRuntimeConnection = reader(shape<RuntimeConnection>({
  available: flag, hosts: strings, target: optional(shape({ host: text, route: text, online: flag, error: stringField })),
  attempt: optional(shape({
    id: text, host: text, state: choice('connecting', 'ready', 'failed'), error: stringField,
    prompt: optional(shape({ id: text, kind: choice('confirm', 'secret', 'notice'), text })),
  })),
}), '运行端连接');

export const isAccountProfile = shape<NonNullable<AccountStatus['profile']>>({ id: text, name: text, avatar: stringField });
export const isAccountStatus = shape<AccountStatus>({
  state: choice('signed-out', 'authorizing', 'signed-in', 'offline'), website: text, profile: optional(isAccountProfile),
  authorization: optional(shape({ methods: isAccountMethods, passwordLogin: flagField, code: text, url: text, browserUrl: text, expiresAt: finite })),
  issue: optional(choice('unavailable', 'denied', 'expired', 'cancelled', 'credentials', 'revocation', 'policy')),
});
export const readAccountStatus = reader(isAccountStatus, '账号状态');
export const isWorkspace = shape<Workspace>({ id: text, name: text, path: stringField, restoredFrom: stringField });
export const readWorkspace = reader(isWorkspace, '工作区');
export const readPathListing = reader(shape<PathListing>({
  path: text, parent: stringField, separator: choice('/', '\\'), file: stringField, host: stringField,
  entries: list(shape({ name: text, path: text, kind: choice('directory', 'file') })),
  locations: optional(list(shape({
    path: text, name: stringField, kind: choice('home', 'desktop', 'documents', 'downloads', 'drive', 'workspace'),
  }))),
}), '路径列表');

export const isWorkbenchRecord = shape<WorkbenchRecord>({
  key: text, workspaceId: stringField, sessionId: stringField, kind: choice('composer', 'editor', 'editors', 'tools'),
  slot: text, value: isJsonValue, revision: finite,
});
export const readWorkbenchRecord = reader(isWorkbenchRecord, '工作台记录');
export const readWorkbenchRecords = reader(list(isWorkbenchRecord), '工作台记录列表');
export const isReceipt = shape<Receipt>({
  pendingId: stringField, sessionId: text, goalId: stringField, requestId: text, submissionId: stringField,
  state: choice('queued', 'active', 'supplement', 'applied', 'cancelled', 'complete', 'failed'), turnId: stringField,
});
export const readReceipt = reader(isReceipt, '消息回执');
export const readToolResult = reader(isToolResult, '工具响应');

const wordPoint = shape({ paragraphId: text, offset: finite });
const textPoint = shape({ line: finite, column: finite });
const anchors = {
  docx: shape<Extract<OfficeAnchor, { format: 'docx' }>>({
    format: choice('docx'), start: optional(wordPoint), end: optional(wordPoint), nodes: optional(strings),
    tableId: stringField, reviewMode: optional(choice('final', 'original')),
  }),
  xlsx: shape<Extract<OfficeAnchor, { format: 'xlsx' }>>({ format: choice('xlsx'), sheet: text, ranges: strings }),
  pptx: shape<Extract<OfficeAnchor, { format: 'pptx' }>>({
    format: choice('pptx'), slideId: text, shapes: strings, cell: stringField,
    range: optional(shape({ shapeId: text, start: finite, end: finite })),
  }),
  pdf: shape<Extract<OfficeAnchor, { format: 'pdf' }>>({
    format: choice('pdf'), page: finite, targets: optional(list(shape({ type: text, address: isObject }))),
    text: optional(shape({ start: finite, end: finite })), rect: optional(shape({ x: finite, y: finite, width: finite, height: finite })),
  }),
};
function anchor(value: unknown): value is OfficeAnchor {
  return anchors.docx(value) || anchors.xlsx(value) || anchors.pptx(value) || anchors.pdf(value);
}

// Output references include resolved excerpts and skill data that a fresh
// reference request must never be allowed to supply.
const fileReference = shape<Extract<ConversationReference, { kind: 'file' | 'directory' }>>({
  kind: choice('file', 'directory'), path: text, workspaceId: stringField, name: stringField,
});
const textReference = shape<Extract<ConversationReference, { kind: 'text' }>>({
  kind: choice('text'), path: text, workspaceId: stringField, version: text, encoding: stringField,
  draftVersion: stringField, start: textPoint, end: textPoint, excerpt: stringField,
});
const documentReference = shape<Extract<ConversationReference, { kind: 'document' }>>({
  kind: choice('document'), documentId: text, revision: finite, version: stringField, selectionVersion: stringField,
  anchor, name: stringField, path: stringField, workspaceId: stringField, resourceId: stringField,
  excerpt: stringField, savedSelection: optional(choice(true)), transientPdf: optional(choice(true)),
});
const resourceReference = shape<Extract<ConversationReference, { kind: 'resource' }>>({
  kind: choice('resource'), id: text, name: stringField,
});
const skillReference = shape<Extract<ConversationReference, { kind: 'skill' }>>({
  kind: choice('skill'), id: text, name: stringField, content: stringField, path: stringField, version: stringField, readOnly: flagField,
});
export function isConversationReference(value: unknown): value is ConversationReference {
  return fileReference(value) || textReference(value) || documentReference(value) || resourceReference(value) || skillReference(value);
}
export const isConversationReferences = list(isConversationReference);
export const readConversationReferences = reader(isConversationReferences, '会话引用');

export const isDraft = shape<Draft>({
  kind: choice('message', 'provider', 'settings'), target: text, slot: stringField, version: finite, body: text,
  directive: optional(choice('goal')), template: stringField, references: isConversationReferences,
  copyFrom: optional(shape({ turnId: text, requestId: text })), secret: stringField, pendingRequestId: stringField,
  submission: optional(shape({ version: finite, requestId: text, submissionId: stringField })),
});
export const readDraft = reader(isDraft, '草稿');
export const isTemplate = shape<Template>({
  id: text, name: text, directoryName: text, purpose: text, category: text, tags: strings,
  source: optional(choice('bundled', 'user')),
  variants: optional(list(shape({ name: text, path: text, language: stringField, fallback: flagField }))),
  entryVersion: stringField, body: text, path: stringField, language: stringField, version: stringField,
});
export const readTemplate = reader(isTemplate, '模板');

interface QueueChange {
  restored?: WorkbenchRecord;
  draft?: { text: string; references: ConversationReference[] };
  paused?: boolean;
  removed?: number;
  pendingId?: string;
  requestId?: string;
}
export const readMessageQueue = reader(shape<QueueChange>({
  restored: optional(isWorkbenchRecord), draft: optional(shape({ text, references: isConversationReferences })),
  paused: flagField, removed: numberField, pendingId: stringField, requestId: stringField,
}), '队列变更');
export const readRestoredQueue = reader(shape<{ restored: WorkbenchRecord }>({ restored: isWorkbenchRecord }), '恢复的草稿');

const isMedia = shape<MediaCapabilities>({
  imageInput: flagField, audioInput: flagField, videoInput: flagField, videoAudio: flagField,
  imageOutput: flagField, audioOutput: flagField, tools: flagField, maxInputBytes: numberField, maxDuration: numberField,
  voice: stringField, imageApi: optional(choice('model', 'images')), audioApi: optional(choice('model', 'speech')),
});
export const isModel = shape<Model>({
  id: text, label: text, contextWindow: numberField, inputLimit: numberField, outputLimit: numberField,
  defaultOutputTokens: numberField, chatOutputLimitField: optional(choice('max_completion_tokens', 'max_tokens')),
  vision: flagField, media: optional(isMedia),
  thinking: shape({
    reasoning: flagField, adjustable: flagField, levels: optional(strings), defaultLevel: stringField,
    modes: optional(list(choice('on', 'off', 'auto'))), budget: optional(shape({ min: numberField, max: numberField })),
    outputTokensByLevel: optional(valuesOf(finite)),
    limitsByLevel: optional(valuesOf(shape({ inputLimit: numberField, outputLimit: numberField }))),
    budgetOutsideOutput: flagField, fields: optional(shape({ level: stringField, mode: stringField, budget: stringField })),
  }),
});
const providerFields = {
  id: text, name: text, url: text, protocol: choice(...protocols), presetId: stringField, modelSource: optional(choice('custom')),
  models: list(isModel), manualModels: list(isModel), mediaOverrides: optional(valuesOf(isMedia)),
};
export const isStoredProvider = shape<Provider>({ ...providerFields, secret: stringField });
export const isProvider = shape<Omit<Provider, 'secret'> & { hasKey: boolean }>({ ...providerFields, hasKey: flag });
export const readProvider = reader(isProvider, '提供商');
export const isProviderCatalog = shape<ProviderCatalog>({
  presets: list(shape({
    id: text, name: text, group: choice('domestic', 'international', 'local'), protocol: choice(...protocols),
    url: stringField, urlExample: stringField, models: list(isModel),
  })),
  protocols: list(shape({ id: choice(...protocols), name: text, requestPath: text })),
});
export const readProviderCatalog = reader(isProviderCatalog, '提供商目录');

export const isModelSelection = shape<ModelSelection>({
  providerId: text, modelId: text,
  thinking: optional(shape({ level: stringField, mode: optional(choice('on', 'off', 'auto')), budget: numberField })),
});
const isEntry = choice(...entryNames, 'peer');
export const inputFields = {
  pendingId: stringField, pendingVersion: numberField, recoveredAs: stringField, questionId: stringField,
  requestId: text, text, references: isConversationReferences, prompt: text,
  referenceText: optional(list(shape({ resourceId: text, text }))), model: optional(isModelSelection),
  source: shape({ kind: choice('user', 'session', 'goal', 'goal-check'), sessionId: stringField, turnId: stringField }),
  entry: optional(isEntry), directive: optional(choice('goal')), at: text,
};
export const isInput = shape<Input>(inputFields);
export const isApprovalTarget = shape<ApprovalTarget>({
  kind: choice('file', 'directory', 'operation'), value: text, label: stringField,
  diagnostic: optional(shape({ kind: choice('syntax', 'unsupported', 'dynamic', 'write', 'risk'), message: text, line: numberField })),
  capability: optional(choice('browser.tab', 'computer.control')),
});
export const isApprovalRule = shape<ApprovalRule>({
  id: text, tool: text, scope: choice('session', 'workspace'), workspaceId: stringField, sessionId: stringField,
  target: isApprovalTarget, createdAt: text,
});
export const toolCallFields = {
  id: text, name: text, input: isObject, binding: stringField,
  state: choice('pending', 'permission', 'running', 'uncertain', 'done'), readOnly: flagField,
  mediaJob: optional(shape({ target: text, path: text })),
  question: optional(shape({
    id: text, questions: list(shape({
      question: text, type: choice('single', 'multiple', 'text'),
      options: list(shape({ label: text, description: stringField, recommended: flagField })),
    })),
    answers: optional(list(nullable(shape({ selected: strings, text })))),
  })),
  uncertainty: optional(choice('interrupted', 'cancelled', 'timed-out')),
  authorization: optional(shape({
    id: text, targets: list(isApprovalTarget), once: flagField, directoryTargets: optional(list(isApprovalTarget)),
    decision: optional(choice('allow', 'deny')), scope: optional(choice('session', 'workspace')),
    targetKind: optional(choice('file', 'directory', 'operation')), decidedAt: stringField,
  })),
  result: optional(isToolResult), completion: optional(isToolResult),
};
export const isToolCall = shape<ToolCall>(toolCallFields);
export const isMediaBlock = shape<MediaBlock>({
  type: choice('image', 'audio'), resource: text, name: text, mime: text, transcript: stringField,
  duration: numberField, width: numberField, height: numberField,
});
const textBlock = shape({ type: choice('text'), text });
export const assistantFields = {
  kind: choice('assistant'), text, reasoning: stringField, reasoningDurationMs: numberField,
  content: optional(list(value => textBlock(value) || isMediaBlock(value))),
  tools: list(isToolCall), continuation: optional(isObject), continuationModel: optional(isModelSelection),
};
const assistant = shape<AssistantStep>(assistantFields);
const supplement = shape<SupplementStep>({ kind: choice('supplement'), input: isInput });
const steps = list((value): value is Step => assistant(value) || supplement(value));
const usage = optional(shape({ input: numberField, output: numberField, total: numberField }));
const usageAttempts = optional(list(shape({ id: text, kind: choice('conversation', 'compression', 'goal-check'), usage })));
const skipped = optional(list(shape({ item: text, reason: text, evidence: text })));
export const isSessionGoal = shape<SessionGoal>({
  id: text, objective: text, revision: numberField, pendingRequestId: stringField,
  status: choice('active', 'paused', 'blocked', 'complete', 'partial'), skipped,
  checkSessionId: stringField, checkingTurnId: stringField, blockedTurnId: stringField, reason: stringField,
});
export const turnFields = {
  id: text, input: isInput, interruptedText: stringField, pendingMedia: optional(choice('image', 'audio')),
  failureCode: optional(choice('model-configuration', 'model-network', 'model-timeout', 'model-rate-limit', 'model-http', 'system-prompt')),
  receivedMedia: optional(list(shape({ offset: finite, block: isMediaBlock }))),
  status: choice('running', 'waiting', 'stopping', 'stopped', 'failed', 'complete'), stage: choice('model', 'tools'),
  steps, supplements: list(isInput), cancelledSupplements: list(isInput),
  children: list(shape({ sessionId: text, requestId: text })), model: optional(isModelSelection),
  estimate: numberField, inputBudget: numberField, usage, usageAttempts, retryRequestId: stringField,
  goalId: stringField, goalRevisionAtStart: numberField,
  goalCheck: optional(shape({
    sessionId: text, turnId: text, goalRevision: numberField, status: choice('running', 'complete', 'stopped', 'failed'),
    result: optional(shape({
      outcome: choice('complete', 'continue', 'partial', 'blocked'), evidence: strings, gaps: strings, skipped, notes: optional(strings),
    })),
    steps: optional(steps), usage, usageAttempts,
  })),
  executionEntry: optional(isEntry), startedAt: text, endedAt: stringField,
};
export const isTurn = shape<Turn>(turnFields);
export const readTurn = reader(isTurn, '对话轮次');

export const sessionFields = {
  id: text, name: text, createdAt: text, updatedAt: text, parentId: stringField, goal: optional(isSessionGoal),
  goalChecker: stringField, workspaceId: stringField,
  archive: optional(shape({ at: text, workspaceId: stringField, workspaceName: stringField })),
  systemPrompt: text, promptLanguage: optional(choice('zh-CN', 'en-US')),
  template: optional(shape({ id: text, name: text, language: stringField, version: stringField })),
  model: optional(isModelSelection), permissionMode: optional(choice('read-only', 'approval', 'full')),
  queue: list(isInput), queuePaused: flagField, queueSerial: numberField,
  queueHistory: optional(list(shape({ action: choice('edit', 'remove', 'withdraw', 'clear'), at: text, input: isInput }))),
  activeTurnId: stringField, replacement: optional(shape({ targetTurnId: text, input: isInput })),
  summaries: optional(list(shape({
    turnIds: strings, blocks: optional(shape({ first: finite, last: finite })), sourceVersion: text, evidenceVersion: numberField,
    sourceSummaries: optional(strings), method: optional(choice('model', 'refined', 'excerpt', 'local')), text,
  }))),
};
export const isSession = shape<Session>({ ...sessionFields, turns: list(isTurn) });
export const readSession = reader(isSession, '会话');

interface MessageReceipt { receipt: Receipt; sessionId: string; turn?: Turn }
export const isMessageReceipt = shape<MessageReceipt>({ receipt: isReceipt, sessionId: text, turn: optional(isTurn) });
export const readMessageReceipt = reader(nullable(isMessageReceipt), '消息回执');

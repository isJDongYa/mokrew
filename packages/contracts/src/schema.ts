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
import { isObject, itemAt, isList } from './field-values.js';
import type { DocumentEntry } from '@mokrew/growth.documents/documents';
import type { ConversationReference } from './references.js';

export function named<T extends { id: string; name: string }>(items: readonly T[], target: string, label: string,
  matchesName: (item: T) => boolean = item => item.name === target): T {
  const direct = items.find(item => item.id === target);
  if (direct) return direct;
  const matches = items.filter(matchesName);
  if (matches.length === 1) return itemAt(matches, 0);
  if (matches.length > 1) throw new Error(label + '名称重复，请使用 ID');
  throw new Error('未找到' + label + ' ' + target);
}

export const protocols = [
  'openai-responses', 'openai-chat', 'anthropic-messages', 'gemini-generate',
] as const;
export type Protocol = typeof protocols[number];

export interface ThinkingCapability {
  reasoning?: boolean;
  adjustable?: boolean;
  levels?: string[];
  defaultLevel?: string;
  modes?: ('on' | 'off' | 'auto')[];
  budget?: { min?: number; max?: number };
  outputTokensByLevel?: Readonly<Record<string, number>>;
  limitsByLevel?: Readonly<Record<string, { inputLimit?: number; outputLimit?: number }>>;
  budgetOutsideOutput?: boolean;
  fields?: { level?: string; mode?: string; budget?: string };
}
export interface Thinking {
  level?: string;
  mode?: 'on' | 'off' | 'auto';
  budget?: number;
}
export type MediaKind = 'image' | 'audio';
export interface MediaCapabilities {
  imageInput?: boolean;
  audioInput?: boolean;
  videoInput?: boolean;
  videoAudio?: boolean;
  imageOutput?: boolean;
  audioOutput?: boolean;
  tools?: boolean;
  maxInputBytes?: number;
  maxDuration?: number;
  voice?: string;
  imageApi?: 'model' | 'images';
  audioApi?: 'model' | 'speech';
}
export interface Model {
  id: string;
  label: string;
  contextWindow?: number;
  inputLimit?: number;
  outputLimit?: number;
  defaultOutputTokens?: number;
  chatOutputLimitField?: 'max_completion_tokens' | 'max_tokens';
  vision?: boolean;
  media?: MediaCapabilities;
  thinking: ThinkingCapability;
}
export interface Provider {
  mediaOverrides?: Record<string, MediaCapabilities>;
  id: string;
  name: string;
  url: string;
  protocol: Protocol;
  presetId?: string;
  modelSource?: 'custom';
  secret?: string;
  models: Model[];
  manualModels: Model[];
}
export interface ModelSelection {
  providerId: string;
  modelId: string;
  thinking?: Thinking;
}

export function withDefaultThinking(selection: ModelSelection, model: Model): ModelSelection {
  const level = model.thinking.defaultLevel;
  return selection.thinking || !level ? selection : { ...selection, thinking: { level } };
}

export function providerModels(provider: Pick<Provider, 'models' | 'manualModels'>): Model[] {
  const models = new Map(provider.models.map(model => [model.id, model]));
  for (const model of provider.manualModels) if (!models.has(model.id)) models.set(model.id, model);
  return [...models.values()];
}
export interface Workspace {
  id: string;
  name: string;
  path?: string;
  restoredFrom?: string;
}
export interface FileSearchHit {
  path: string;
  line: number;
  column: number;
  length: number;
  text: string;
}
export interface FileSearchReport {
  hits: FileSearchHit[];
  paths: string[];
  count: number;
  rows: number;
  version: string;
}
export interface FileReplaceReport { paths: string[]; count: number }
export interface Resource {
  size?: number;
  mediaOrigin?: 'generated' | 'observation' | 'reference';
  duration?: number;
  sourcePath?: string;
  id: string;
  name: string;
  mime: string;
  file: string;
  workspaceId?: string;
  sessionId?: string;
}
export interface PromptVariant { name: string; path: string; language?: string; fallback?: boolean }
export interface TemplateSummary {
  id: string;
  name: string;
  directoryName: string;
  purpose: string;
  category: string;
  tags: string[];
  source?: 'bundled' | 'user';
  variants?: PromptVariant[];
  entryVersion?: string;
}
export interface Template extends TemplateSummary { body: string; path?: string; language?: string; version?: string }
export interface SessionTemplate { id: string; name: string; language?: string; version?: string }
export const defaultPromptId = 'mokrew-default';
export function promptVariant(variants: readonly PromptVariant[], language?: string): PromptVariant | undefined {
  const base = language?.split('-')[0];
  return (language ? variants.find(item => item.language === language) : undefined)
    ?? (base ? variants.find(item => item.language === base)
      ?? variants.find(item => item.language?.startsWith(base + '-')) : undefined)
    ?? variants.find(item => item.language === 'en')
    ?? variants.find(item => item.language?.startsWith('en-'))
    ?? (!language ? variants.find(item => item.language) : undefined);
}
export interface PromptTemplateVariable { name: string; type: string; description: string; example: string }
export interface Source {
  kind: 'user' | 'session' | 'goal' | 'goal-check';
  sessionId?: string;
  turnId?: string;
}
export interface Input {
  /** Stable display handle for an item while queued, including after reordering. */
  pendingId?: string;
  pendingVersion?: number;
  recoveredAs?: string;
  questionId?: string;
  requestId: string;
  text: string;
  references: ConversationReference[];
  prompt: string;
  referenceText?: { resourceId: string; text: string }[];
  model?: ModelSelection;
  source: Source;
  entry?: import('./entries.js').ExecutionEntry;
  directive?: 'goal';
  at: string;
}
export interface ResultView {
  type: 'file' | 'document' | 'webpage';
  resource: string;
  name: string;
  path?: string;
}
export interface ToolOutputFile {
  name: string;
  resource: string;
  bytes: number;
  preview: string;
}
export interface TextPage {
  fromLine: number;
  bytes: number;
  nextCursor: string | null;
}
export const inlineToolResultBytes = 24_000;
export const toolResultPreviewBytes = 3500;
export const toolResultMime = 'application/json; charset=utf-8';
export interface ToolResult {
  ok: boolean;
  text: string;
  summary?: Record<string, unknown>;
  failure?: 'failed' | 'cancelled' | 'timed-out';
  value?: unknown;
  resources?: string[];
  views?: ResultView[];
  /** Decrypted PDF content is transient and must not become a disk resource. */
  transientPdf?: true;
  detailResource?: string;
  outputFiles?: ToolOutputFile[];
  page?: TextPage;
}
export interface CommandDiagnostic {
  kind: 'syntax' | 'unsupported' | 'dynamic' | 'write' | 'risk';
  message: string;
  line?: number;
}
export function commandDiagnosticText({ line, message }: CommandDiagnostic): string {
  return line ? '第 ' + line + ' 行 ' + message : message;
}
export interface ApprovalTarget {
  kind: 'file' | 'directory' | 'operation';
  value: string;
  label?: string;
  /** Explanation of the command check, independent of the capability and its identity. */
  diagnostic?: CommandDiagnostic;
  /** An operation capability shared by multiple tools. */
  capability?: 'browser.tab' | 'computer.control';
}
export function approvalTargetLabel(target: ApprovalTarget, fallback = target.value): string {
  const label = target.label ?? fallback;
  return target.diagnostic ? commandDiagnosticText(target.diagnostic) + '\n' + label : label;
}
export interface ApprovalRule {
  id: string;
  tool: string;
  scope: 'session' | 'workspace';
  workspaceId?: string;
  sessionId?: string;
  target: ApprovalTarget;
  createdAt: string;
}
export interface ToolAuthorization {
  id: string;
  targets: ApprovalTarget[];
  once?: boolean;
  directoryTargets?: ApprovalTarget[];
  decision?: 'allow' | 'deny';
  scope?: ApprovalRule['scope'];
  targetKind?: ApprovalTarget['kind'];
  decidedAt?: string;
}
export interface GenerationJob {
  target: string;
  path: string;
}
export interface ToolCall {
  mediaJob?: GenerationJob;
  id: string;
  name: string;
  input: Record<string, unknown>;
  binding?: string;
  state: 'pending' | 'permission' | 'running' | 'uncertain' | 'done';
  question?: import('./questions.js').QuestionRequest;
  readOnly?: boolean;
  uncertainty?: 'interrupted' | 'cancelled' | 'timed-out';
  authorization?: ToolAuthorization;
  result?: ToolResult;
  /** Final outcome for display when the original model observation was still in progress. */
  completion?: ToolResult;
}
export interface TextBlock { type: 'text'; text: string }
export interface MediaBlock {
  type: MediaKind;
  resource: string;
  name: string;
  mime: string;
  transcript?: string;
  duration?: number;
  width?: number;
  height?: number;
}
export type ReplyBlock = TextBlock | MediaBlock;
export interface AssistantStep {
  kind: 'assistant';
  text: string;
  content?: ReplyBlock[];
  reasoning?: string;
  reasoningDurationMs?: number;
  tools: ToolCall[];
  continuation?: Record<string, unknown>;
  continuationModel?: ModelSelection;
}
export interface SupplementStep { kind: 'supplement'; input: Input }
export type Step = AssistantStep | SupplementStep;
export interface Usage { input?: number; output?: number; total?: number }
export interface ModelUsageAttempt {
  id: string;
  kind: 'conversation' | 'compression' | 'goal-check';
  usage?: Usage;
}
export interface SkippedGoalItem {
  item: string;
  reason: string;
  evidence: string;
}
export interface GoalCheckResult {
  outcome: 'complete' | 'continue' | 'partial' | 'blocked';
  evidence: string[];
  gaps: string[];
  skipped?: SkippedGoalItem[];
  notes?: string[];
}
export interface GoalCheck {
  sessionId: string;
  turnId: string;
  goalRevision?: number;
  status: 'running' | 'complete' | 'stopped' | 'failed';
  result?: GoalCheckResult;
  steps?: Step[];
  usage?: Usage;
  usageAttempts?: ModelUsageAttempt[];
}
export interface SessionGoal {
  id: string;
  objective: string;
  revision?: number;
  pendingRequestId?: string;
  status: 'active' | 'paused' | 'blocked' | 'complete' | 'partial';
  skipped?: SkippedGoalItem[];
  checkSessionId?: string;
  checkingTurnId?: string;
  blockedTurnId?: string;
  reason?: string;
}
export interface Turn {
  /** Display metadata only. Never replay an interrupted stream as an assistant step. */
  interruptedText?: string;
  failureCode?: 'model-configuration' | 'model-network' | 'model-timeout' | 'model-rate-limit' | 'model-http' | 'system-prompt';
  pendingMedia?: MediaKind;
  receivedMedia?: { offset: number; block: MediaBlock }[];
  id: string;
  input: Input;
  status: 'running' | 'waiting' | 'stopping' | 'stopped' | 'failed' | 'complete';
  stage: 'model' | 'tools';
  steps: Step[];
  supplements: Input[];
  cancelledSupplements: Input[];
  children: { sessionId: string; requestId: string }[];
  model?: ModelSelection;
  estimate?: number;
  inputBudget?: number;
  usage?: Usage;
  usageAttempts?: ModelUsageAttempt[];
  retryRequestId?: string;
  goalId?: string;
  goalRevisionAtStart?: number;
  goalCheck?: GoalCheck;
  executionEntry?: import('./entries.js').ExecutionEntry;
  startedAt: string;
  endedAt?: string;
}
export function turnRequestId(turn: Turn): string { return turn.retryRequestId ?? turn.input.requestId }
export function turnEntry(turn: Turn): Input['entry'] { return turn.executionEntry ?? turn.input.entry }
export function resumableTurn(session?: Session): Turn | undefined {
  if (!session || session.archive || session.activeTurnId || session.queue.length || session.replacement) return;
  const turn = session.turns.at(-1);
  return turn?.status === 'failed' && turn.stage === 'model' ? turn : undefined;
}
export type PermissionMode = 'read-only' | 'approval' | 'full';
export type PromptLanguage = 'zh-CN' | 'en-US';
export interface HistorySummary {
  turnIds: string[];
  /** Inclusive message-block indexes in the first and last turn. Block 0 is the opening input. */
  blocks?: { first: number; last: number };
  sourceVersion: string;
  evidenceVersion?: number;
  sourceSummaries?: string[];
  /** How this derived view was produced. Absent on earlier summaries. */
  method?: 'model' | 'refined' | 'excerpt' | 'local';
  text: string;
}

export interface Session {
  id: string;
  name: string;
  createdAt: string;
  updatedAt: string;
  parentId?: string;
  goal?: SessionGoal;
  goalChecker?: string;
  workspaceId?: string;
  archive?: { at: string; workspaceId?: string; workspaceName?: string };
  systemPrompt: string;
  promptLanguage?: PromptLanguage;
  template?: SessionTemplate;
  model?: ModelSelection;
  permissionMode?: PermissionMode;
  queue: Input[];
  queuePaused?: boolean;
  queueSerial?: number;
  queueHistory?: { action: 'edit' | 'remove' | 'withdraw' | 'clear'; at: string; input: Input }[];
  turns: Turn[];
  activeTurnId?: string;
  replacement?: { targetTurnId: string; input: Input };
  summaries?: HistorySummary[];
}
export function sessionPermissionMode(session: Pick<Session, 'permissionMode' | 'goalChecker'>): PermissionMode {
  if (session.goalChecker) return 'read-only';
  const mode = session.permissionMode;
  return mode === 'full' || mode === 'approval' ? mode : 'read-only';
}
export function checkingGoal(session?: Pick<Session, 'goal'>): boolean { return Boolean(session?.goal?.checkingTurnId) }
export function canAssociateWorkspace(session: Session): boolean {
  return !session.archive && !session.parentId && !session.activeTurnId && !session.queue.length
    && (!session.workspaceId || !session.turns.length);
}
export interface Receipt {
  pendingId?: string;
  sessionId: string;
  goalId?: string;
  requestId: string;
  submissionId?: string;
  state: 'queued' | 'active' | 'supplement' | 'applied' | 'cancelled' | 'complete' | 'failed';
  turnId?: string;
}
export interface UncertainEffect {
  sessionId: string;
  turnId: string;
  callId: string;
  tool: string;
  input: Record<string, unknown>;
  result?: ToolResult;
}
export type DraftKind = 'message' | 'provider' | 'settings';
export interface Draft {
  kind: DraftKind;
  target: string;
  slot?: string;
  version: number;
  body: string;
  directive?: Input['directive'];
  template?: string;
  references: ConversationReference[];
  copyFrom?: { turnId: string; requestId: string };
  secret?: string;
  submission?: { version: number; requestId: string; submissionId?: string };
  pendingRequestId?: string;
}

export interface WorkbenchRecord {
  key: string;
  workspaceId?: string;
  sessionId?: string;
  kind: 'composer' | 'editor' | 'editors' | 'tools';
  slot: string;
  value: unknown;
  revision: number;
}

export interface State {
  mediaModels?: Partial<Record<MediaKind, ModelSelection>>;
  account?: import('./account.js').SavedAccount;
  conversationEvidenceVersion: typeof import('./diagnostics.js').conversationEvidenceVersion;
  workbench?: WorkbenchRecord[];
  approvals?: ApprovalRule[];
  environment?: import('./programs.js').EnvironmentPreferences;
  mcpServers?: import('@mokrew/growth.mcp/mcp').McpServer[];
  peers?: import('@mokrew/growth.peers/peers').PeerConfig[];
  invitations?: import('@mokrew/growth.peers/peers').Invitation[];
  peerIdentity?: { key: string; secret: string };
  peerAgreements?: import('@mokrew/growth.peers/peers').PeerAgreement[];
  version: 1;
  revision: number;
  treeId: string;
  workspaces: Workspace[];
  sessions: Session[];
  providers: Provider[];
  resources: Resource[];
  receipts: Receipt[];
  drafts: Draft[];
  configReceipts?: { id: string; value: unknown }[];
  fileMoves?: { revision: number; from: string; to: string }[];
  documents?: DocumentEntry[];
  pdfSigningCertificates?: import('./document-engine.js').StoredPdfSigningCertificate[];
  effects: UncertainEffect[];
  settings: Record<string, unknown>;
  defaultWorkspace?: { id: string; directory: string };
  selectedWorkspaceId?: string;
  workspaceAliases?: Record<string, string>;
  activeProviderId?: string;
  defaultModel?: ModelSelection;
}

type ModelPreferences = Pick<State, 'activeProviderId' | 'defaultModel'> & {
  providers?: readonly Pick<Provider, 'id' | 'modelSource' | 'manualModels'>[];
};

export function selectedProviderId(preferences: ModelPreferences): string | undefined {
  return preferences.activeProviderId ?? preferences.defaultModel?.providerId;
}

export function selectedModel(preferences: ModelPreferences, sessionModel?: ModelSelection): ModelSelection | undefined {
  const providerId = selectedProviderId(preferences);
  if (!providerId) return sessionModel;
  const preferred = preferences.defaultModel?.providerId === providerId ? preferences.defaultModel : undefined;
  const session = sessionModel?.providerId === providerId ? sessionModel : undefined;
  const provider = preferences.providers?.find(item => item.id === providerId && item.modelSource === 'custom');
  if (!provider) return session ?? preferred;

  for (const selection of [session, preferred]) {
    if (!selection) continue;
    const model = provider.manualModels.find(item => item.id === selection.modelId);
    if (!model) continue;
    const { thinking } = selection;
    if (thinking && (model.thinking.adjustable === false
      || (thinking.level !== undefined && model.thinking.levels?.includes(thinking.level) === false))) {
      return withDefaultThinking({ providerId, modelId: model.id }, model);
    }
    return withDefaultThinking(selection, model);
  }
  const first = provider.manualModels[0];
  return first && withDefaultThinking({ providerId, modelId: first.id }, first);
}

export function workspaceByReference(state: Pick<State, 'workspaces' | 'workspaceAliases'>, reference: string): Workspace {
  return named(state.workspaces, reference, '工作区', workspace =>
    workspace.name === reference || state.workspaceAliases?.[workspace.id] === reference);
}

export interface ImagePart { mime: string; data: string; dimensions?: { width: number; height: number } }
export interface MediaInput { type: 'audio' | 'video'; mime: string; data: string; duration?: number }
export interface MediaOutput { type: MediaKind; mime: string; data: string; transcript?: string }
export type OutputBlock = TextBlock | MediaOutput;
export interface MediaProgress { type: MediaKind; phase: 'generating' | 'receiving' | 'saving'; preview?: string; mime?: string }
export interface Generation { type: MediaKind; voice?: string; size?: string }
export type ModelMessage =
  | { role: 'system' | 'user'; text: string; images?: ImagePart[]; media?: MediaInput[] }
  | { role: 'assistant'; text: string; calls?: ModelCall[]; continuation?: Record<string, unknown> }
  | { role: 'tool'; callId: string; name: string; result: ToolResult };
export interface ModelCall { id: string; name: string; input: Record<string, unknown>; binding?: string }
export interface ModelReply {
  content?: OutputBlock[];
  text: string;
  reasoning?: string;
  calls: ModelCall[];
  usage?: Usage;
  continuation?: Record<string, unknown>;
}
export interface ToolDescription {
  name: string;
  description: string;
  parameters: Record<string, unknown>;
}
export interface ContextOptions {
  generate?: Generation;
  mediaJob?: GenerationJob;
  onMediaJob?: (job: GenerationJob) => void;
  onMedia?: (progress: MediaProgress) => void;
  onImage?: (image: MediaOutput) => void;
  allowImageTool?: boolean;
  select: ModelSelection;
  system: string;
  messages: ModelMessage[];
  tools: ToolDescription[];
  budget?: number;
  onDelta?: (text: string) => void;
  onReasoning?: (fullText: string) => void;
  onModelProgress?: (outputStarted?: boolean) => void;
  onUsage?: (attempt: Omit<ModelUsageAttempt, 'kind'>) => void;
  signal: AbortSignal;
}

export function record(value: unknown, caption = '输入'): Record<string, unknown> {
  if (!isObject(value)) {
    throw new Error(`${caption}必须是对象`);
  }
  return value;
}
export function string(value: unknown, caption: string): string {
  if (typeof value !== 'string' || value.trim() === '') throw new Error(`需要${caption}`);
  return value;
}
export function optionalString(value: unknown, caption: string): string | undefined {
  return value === undefined ? undefined : string(value, caption);
}
export function strings(value: unknown, caption: string): string[] {
  if (value === undefined) return [];
  if (!isList(value)) throw new Error(`${caption}必须是列表`);
  return value.map(entry => string(entry, caption));
}
export function errorText(error: unknown): string {
  return error instanceof Error ? error.message : String(error);
}
export function now(): string { return new Date().toISOString() }

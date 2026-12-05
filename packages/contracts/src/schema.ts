import type { DocumentEntry } from '@mokrew/growth.documents/documents';
import type { ConversationReference } from './references.js';

export function named<T extends { id: string; name: string }>(items: readonly T[], target: string, label: string,
  matchesName: (item: T) => boolean = item => item.name === target): T {
  const direct = items.find(item => item.id === target);
  if (direct) return direct;
  const matches = items.filter(matchesName);
  if (matches.length === 1) return matches[0]!;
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
  fields?: { level?: string; mode?: string; budget?: string };
}
export interface Thinking {
  level?: string;
  mode?: 'on' | 'off' | 'auto';
  budget?: number;
}
export interface Model {
  id: string;
  label: string;
  contextWindow?: number;
  outputLimit?: number;
  vision?: boolean;
  thinking: ThinkingCapability;
}
export interface Provider {
  id: string;
  name: string;
  url: string;
  protocol: Protocol;
  presetId?: string;
  secret?: string;
  models: Model[];
  manualModels: Model[];
  discovery?: { time: string; error?: string };
}
export interface ModelSelection {
  providerId: string;
  modelId: string;
  thinking?: Thinking;
}

export function providerModels(provider: Pick<Provider, 'models' | 'manualModels'>): Model[] {
  return [...new Map([...provider.manualModels, ...provider.models].map(model => [model.id, model])).values()];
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
  sourcePath?: string;
  id: string;
  name: string;
  mime: string;
  file: string;
  workspaceId?: string;
  sessionId?: string;
}
export interface TemplateSummary { id: string; name: string; purpose: string; category: string; tags: string[] }
export interface Template extends TemplateSummary { body: string }
export interface SessionTemplate { id: string; name: string }
export interface Source {
  kind: 'user' | 'session';
  sessionId?: string;
  turnId?: string;
}
export interface Input {
  requestId: string;
  text: string;
  references: ConversationReference[];
  prompt: string;
  source: Source;
  at: string;
}
export interface ResultView {
  type: 'file' | 'document' | 'webpage';
  resource: string;
  name: string;
}
export interface ToolResult {
  ok: boolean;
  text: string;
  failure?: 'failed' | 'cancelled' | 'timed-out';
  value?: unknown;
  resources?: string[];
  views?: ResultView[];
  detailResource?: string;
}
export interface ApprovalTarget {
  kind: 'file' | 'directory' | 'operation';
  value: string;
  label?: string;
  /** An operation capability shared by multiple tools. */
  capability?: 'browser.tab' | 'computer.control';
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
export interface ToolCall {
  id: string;
  name: string;
  input: Record<string, unknown>;
  state: 'pending' | 'permission' | 'running' | 'uncertain' | 'done';
  uncertainty?: 'interrupted' | 'cancelled' | 'timed-out';
  authorization?: ToolAuthorization | { target: string; decision?: 'allow' | 'deny' };
  result?: ToolResult;
}
export interface AssistantStep {
  kind: 'assistant';
  text: string;
  reasoning?: string;
  tools: ToolCall[];
  continuation?: Record<string, unknown>;
}
export interface SupplementStep { kind: 'supplement'; input: Input }
export type Step = AssistantStep | SupplementStep;
export interface Usage { input?: number; output?: number; total?: number }
export interface Turn {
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
  error?: string;
  startedAt: string;
  endedAt?: string;
}
export type PermissionMode = 'read-only' | 'approval' | 'full';
export type PromptLanguage = 'zh-CN' | 'en-US';
export interface HistorySummary {
  turnIds: string[];
  sourceVersion: string;
  text: string;
}

export interface Session {
  id: string;
  name: string;
  createdAt: string;
  updatedAt: string;
  parentId?: string;
  workspaceId?: string;
  archive?: { at: string; workspaceId?: string; workspaceName?: string };
  systemPrompt: string;
  promptLanguage?: PromptLanguage;
  template?: SessionTemplate;
  model?: ModelSelection;
  permissionMode?: PermissionMode;
  queue: Input[];
  turns: Turn[];
  activeTurnId?: string;
  replacement?: { targetTurnId: string; input: Input };
  summaries?: HistorySummary[];
}
export function sessionPermissionMode(session: Pick<Session, 'permissionMode'>): PermissionMode {
  const mode = session.permissionMode;
  return mode === 'full' || mode === 'approval' ? mode : 'read-only';
}
export function canAssociateWorkspace(session: Session): boolean {
  return !session.archive && !session.parentId && !session.activeTurnId && !session.queue.length
    && (!session.workspaceId || !session.turns.length);
}
export interface Receipt {
  sessionId: string;
  requestId: string;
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
  version: number;
  body: string;
  references: ConversationReference[];
  copyFrom?: { turnId: string; requestId: string };
  secret?: string;
  submission?: { version: number; requestId: string };
}

export interface WorkbenchRecord {
  key: string;
  workspaceId: string;
  sessionId?: string;
  kind: 'composer' | 'editor' | 'editors' | 'tools';
  slot: string;
  value: unknown;
  revision: number;
}

export interface State {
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
  defaultModel?: ModelSelection;
}

export function workspaceByReference(state: Pick<State, 'workspaces' | 'workspaceAliases'>, reference: string): Workspace {
  return named(state.workspaces, reference, '工作区', workspace =>
    workspace.name === reference || state.workspaceAliases?.[workspace.id] === reference);
}

export interface ImagePart { mime: string; data: string; dimensions?: { width: number; height: number } }
export type ModelMessage =
  | { role: 'system' | 'user'; text: string; images?: ImagePart[] }
  | { role: 'assistant'; text: string; calls?: ModelCall[]; continuation?: Record<string, unknown> }
  | { role: 'tool'; callId: string; name: string; result: ToolResult };
export interface ModelCall { id: string; name: string; input: Record<string, unknown> }
export interface ModelReply {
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
  select: ModelSelection;
  system: string;
  messages: ModelMessage[];
  tools: ToolDescription[];
  budget?: number;
  onDelta?: (text: string) => void;
  onReasoning?: (fullText: string) => void;
  signal: AbortSignal;
}

export function record(value: unknown, caption = '输入'): Record<string, unknown> {
  if (!value || typeof value !== 'object' || Array.isArray(value)) {
    throw new Error(`${caption}必须是对象`);
  }
  return value as Record<string, unknown>;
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
  if (!Array.isArray(value)) throw new Error(`${caption}必须是列表`);
  return value.map(entry => string(entry, caption));
}
export function errorText(error: unknown): string {
  return error instanceof Error ? error.message : String(error);
}
export function now(): string { return new Date().toISOString() }

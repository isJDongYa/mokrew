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
import { isList, isObject, strings } from './field-values.js';
import { isAbsolute, relative, sep } from 'node:path';
import type { ApprovalTarget, PermissionMode, Session, ToolAuthorization, ToolDescription, ToolResult } from './schema.js';
import type { ExecutionEntry } from './entries.js';

export interface ToolContext {
  session: Session;
  entry?: ExecutionEntry;
  homeWorkspaceId?: string;
  turnId: string;
  callId?: string;
  callIndex?: number;
  binding?: string;
  authorization?: ToolAuthorization;
  /** An optional, read-only capability imposed by the invoking host. */
  documentAccess?: import('./document-compatibility.js').DocumentReadAccess;
  /** Publish the eventual terminal outcome without rewriting the model's observation. */
  onTerminalCompletion?: (outcome: Promise<ToolResult>) => void;
  signal: AbortSignal;
}
// Only these in-process replies have a text field defined to be the exact
// JSON representation of their value. A caller cannot opt in with a JSON key.
// The weak membership is consumed once and never retains the session or AST.
const pptxSelections = new WeakSet<ToolResult>();
export function pptxSelectionReply(value: unknown, views: NonNullable<ToolResult['views']>): ToolResult {
  const result = Object.freeze({ ok:true, get text() { return JSON.stringify(value) }, value, views });
  pptxSelections.add(result);
  return result;
}
export const takePptxSelectionReply = (result:ToolResult) => pptxSelections.delete(result);

// Authorization follows the live read while it is compacted. It is never
// serialized in the JSON returned to a tool caller.
export type ResourceAccessCheck = (context?: ToolContext) => void;
const replyAccess = new WeakMap<ToolResult,ResourceAccessCheck>();
export function withToolResultAccess<T extends ToolResult>(reply:T,check:ResourceAccessCheck):T {
  replyAccess.set(reply,check);
  return reply;
}
export const toolResultAccess = (reply:ToolResult) => replyAccess.get(reply);

export interface PreparedTool {
  question?: import('./questions.js').QuestionRequest;
  canRetry: boolean;
  readOnly?: boolean;
  approvalTargets?: ApprovalTarget[];
  confirmOnce?: boolean;
  execute(): Promise<ToolResult> | ToolResult;
}
export interface ToolAvailability {
  session?: Pick<Session, 'id' | 'parentId' | 'workspaceId' | 'activeTurnId' | 'goalChecker'>;
  entry?: ExecutionEntry;
  homeWorkspaceId?: string;
  mode?: PermissionMode;
  inputBudget?: number;
}

export interface ToolSource {
  warm(context: ToolAvailability, signal: AbortSignal): Promise<void>;
  entries(context: ToolAvailability): Tool[];
  resolve(name: string, context: ToolAvailability): Tool | undefined;
}

export class StaleToolError extends Error {}
export class UncertainToolError extends Error {}

export class ToolExecutionError extends Error {
  constructor(cause: unknown, readonly result: ToolResult) {
    super(cause instanceof Error ? cause.message : String(cause), { cause });
    if (cause instanceof Error) this.name = cause.name;
  }
}
type Args = Record<string, unknown>;
type Prepare = (args: Args, context: ToolContext) => PreparedTool | Promise<PreparedTool>;

export interface Tool extends ToolDescription {
  prepare: Prepare;
  /** A live binding can disappear when the external application disconnects. */
  binding?: string | undefined;
  readOnly?: boolean | 'per-call';
  rootSessionOnly?: boolean;
  /** Checked on the execution host for each catalogue and again before planning a call. */
  probe?: (context: ToolAvailability, signal: AbortSignal) => Promise<boolean>;
  parametersFor?: (context: ToolAvailability) => Args;
  enabled?: (context?: ToolAvailability) => boolean;
}

export function sessionOwner(context: ToolContext): string | undefined {
  return context.session.id === 'workbench' ? undefined : context.session.id;
}

export function tool(name: string, description: string, properties: Args, required: string[], prepare: Prepare, readOnly: Tool['readOnly'] = false): Tool {
  return { name, description, parameters: { type: 'object', properties, required, additionalProperties: false }, prepare, readOnly };
}

function matchesType(value: unknown, type: unknown): boolean {
  if (isList(type)) return type.some(item => matchesType(value, item));
  switch (type) {
    case 'integer': return Number.isSafeInteger(value);
    case 'number': return typeof value === 'number' && Number.isFinite(value);
    case 'array': return isList(value);
    case 'object': return value !== null && typeof value === 'object' && !Array.isArray(value);
    case 'null': return value === null;
    case 'string': case 'boolean': return typeof value === type;
    default: return true;
  }
}

export function validateToolInput(input: Args, parameters: Args, path = ''): void {
  const properties = isObject(parameters.properties) ? parameters.properties : {};
  const required = parameters.required ?? [];
  if (!strings(required)) throw new TypeError('工具必填字段列表无效');
  for (const key of required) {
    if (input[key] === undefined) throw new Error('缺少工具参数 ' + path + key);
  }
  for (const [key, value] of Object.entries(input)) {
    if (parameters.additionalProperties === false && !Object.hasOwn(properties, key)) {
      throw new Error('未定义的工具参数 ' + path + key);
    }
    const field = Object.hasOwn(properties, key) ? properties[key] : undefined;
    if (field === undefined) continue;
    if (!isObject(field)) throw new TypeError('工具参数定义无效 ' + path + key);
    if (!matchesType(value, field.type) || (isList(field.enum) && !field.enum.includes(value))) {
      throw new Error('工具参数类型或取值无效 ' + path + key);
    }
    if (isObject(value) && field.properties) {
      validateToolInput(value, field, path + key + '.');
    }
  }
}

export function inside(root: string, path: string): boolean {
  const rest = relative(root, path);
  return rest !== '..' && !rest.startsWith('..' + sep) && !isAbsolute(rest);
}

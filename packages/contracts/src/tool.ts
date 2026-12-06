import { isAbsolute, relative, sep } from 'node:path';
import type { ApprovalTarget, Session, ToolDescription, ToolResult } from './schema.js';

export interface ToolContext {
  session: Session;
  homeWorkspaceId?: string;
  turnId: string;
  callId?: string;
  callIndex?: number;
  signal: AbortSignal;
}
export interface PreparedTool {
  canRetry: boolean;
  approvalTargets?: ApprovalTarget[];
  confirmOnce?: boolean;
  execute(): Promise<ToolResult> | ToolResult;
}

export class ToolExecutionError extends Error {
  constructor(cause: unknown, readonly result: ToolResult) {
    super(cause instanceof Error ? cause.message : String(cause), { cause });
    if (cause instanceof Error) this.name = cause.name;
  }
}
type Args = Record<string, unknown>;
type Prepare = (args: Args, context: ToolContext) => PreparedTool;

export interface Tool extends ToolDescription { prepare: Prepare; readOnly?: boolean; rootSessionOnly?: boolean; enabled?: () => boolean }

export function sessionOwner(context: ToolContext): string | undefined {
  return context.session.id === 'workbench' ? undefined : context.session.id;
}

export function tool(name: string, description: string, properties: Args, required: string[], prepare: Prepare, readOnly = false): Tool {
  return { name, description, parameters: { type: 'object', properties, required, additionalProperties: false }, prepare, readOnly };
}

export function inside(root: string, path: string): boolean {
  const rest = relative(root, path);
  return rest !== '..' && !rest.startsWith('..' + sep) && !isAbsolute(rest);
}


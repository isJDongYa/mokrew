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
import { optionalField } from '@mokrew/contracts/field-values';
import { createHash } from 'node:crypto';
import type { FileEnvironment, ProcessEnvironment } from '@mokrew/contracts/environment';
import type { ShellLaunch } from '@mokrew/contracts/programs';
import { commandDiagnosticText, sessionPermissionMode } from '@mokrew/contracts/schema';
import type { ApprovalTarget, CommandDiagnostic } from '@mokrew/contracts/schema';
import type { ToolContext } from '@mokrew/contracts/tool';
import type { Environment } from '@mokrew/growth.environment/environment';
import { parseCmd } from './cmd-syntax.js';
import { checkNativeShell } from './native-shell-policy.js';
import type { NativeShellSyntax } from './native-shell-syntax.js';
import { parsePowerShell } from './powershell-syntax.js';
import { checkShell } from './shell-policy.js';
import { diagnostic } from './shell-diagnostic.js';
import { inspectNativeRisk, inspectShellCommand } from './shell-risk.js';
import type { Risk } from './shell-risk.js';

export type PreparedShell = Awaited<ReturnType<Environment['prepareShell']>>;

export async function checkTerminalCommand(files: FileEnvironment, processes: Pick<ProcessEnvironment, 'spawn'>,
  probe: ProcessEnvironment['probeCommand'], context: ToolContext, prepared: PreparedShell, command: string, cwd: string,
  workspace: string, destination: { id?: string; label?: string; connection?: string }) {
  const mode = context.callId === undefined ? 'full' : sessionPermissionMode(context.session);
  const kind = prepared.shell.shell;
  if (kind === 'cmd' && cwd.startsWith('\\\\')) throw new Error('CMD 工作目录需要本地驱动器路径，UNC 目录请使用 PowerShell');
  let risk: Risk | undefined;
  let native: NativeShellSyntax | undefined;
  let parsed: ReturnType<typeof inspectShellCommand>['parsed'];
  if (kind === 'powershell') {
    try { native = await parsePowerShell(processes, prepared.launch, command, context.signal) }
    catch (error) {
      context.signal.throwIfAborted();
      const fallback = inspectShellCommand(command).risk;
      risk = fallback?.action === 'block' || fallback?.action === 'confirm' ? fallback : { action: 'unparsed', diagnostic: diagnostic(error) };
    }
  } else if (kind === 'cmd') native = parseCmd(command);
  else ({ parsed, risk } = inspectShellCommand(command, 0, prepared.shell.path));
  if (native && (kind === 'powershell' || kind === 'cmd')) risk = inspectNativeRisk(kind, native);
  if (risk?.action === 'block') throw new Error('危险命令已拦截。' + commandDiagnosticText(risk.diagnostic));
  if (mode === 'read-only' && risk) throw new Error('只读模式拦截命令。' + commandDiagnosticText(risk.diagnostic));

  const confirmOnce = risk?.action === 'confirm' || (risk?.action === 'unparsed' && mode === 'approval')
    || context.authorization?.once === true;
  if (confirmOnce && context.callId === undefined) throw new Error('请在会话中单次授权此终端命令');
  let checked: { launch: ShellLaunch } | { diagnostic: CommandDiagnostic } | undefined;
  if (mode !== 'full' && !risk && !confirmOnce && !context.authorization) {
    if (parsed) checked = checkShell(files, probe, parsed, cwd, workspace, prepared.launch);
    else if (native && (kind === 'cmd' || kind === 'powershell')) {
      try { checked = { launch: checkNativeShell(files, probe, kind, native, command, cwd, prepared.forCommand, prepared.launch.env) } }
      catch (error) { checked = { diagnostic: diagnostic(error) } }
    }
  }
  const verified = checked && 'launch' in checked ? checked.launch : undefined;
  const reason = risk?.diagnostic ?? (checked && 'diagnostic' in checked ? checked.diagnostic : undefined);
  if (mode === 'read-only' && !verified) {
    const shell = kind === 'powershell' ? 'PowerShell · ' : kind === 'cmd' ? 'CMD · ' : '';
    throw new Error('只读模式拦截命令。' + shell + (reason ? commandDiagnosticText(reason) : '命令未确认为只读'));
  }
  let approvals: ApprovalTarget[] | undefined;
  if (!verified && (mode === 'approval' || confirmOnce)) {
    const input = [cwd, command, kind, prepared.shell.path];
    const value = createHash('sha256').update(JSON.stringify(destination.id
      ? [destination.id, destination.connection ?? null, ...input] : input)).digest('hex');
    approvals = [{ kind: 'operation', value, ...optionalField('diagnostic', reason), label: [destination.label,
      kind === 'posix' ? undefined : prepared.shell.path, cwd, command].filter(text => text !== undefined).join('\n') }];
  }
  return { launch: verified ?? prepared.launch, readOnly: Boolean(verified), approvals, confirmOnce };
}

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
import { finite, isList, isObject } from '@mokrew/contracts/field-values';
import { dirname } from 'node:path';
import type { ProcessEnvironment } from '@mokrew/contracts/environment';
import type { ShellLaunch } from '@mokrew/contracts/programs';
import type { NativeShellSyntax } from './native-shell-syntax.js';

function diagnostic(value:unknown):value is NativeShellSyntax['uncertainty'] {
  return value===undefined || isObject(value) && typeof value.kind==='string'
    && ['syntax','unsupported','dynamic','write','risk'].includes(value.kind)
    && typeof value.message==='string' && (value.line===undefined || finite(value.line));
}

function isSyntax(value:unknown):value is NativeShellSyntax {
  if(!isObject(value)||!isList(value.calls)||!isList(value.writes)||typeof value.checkedStructure!=='boolean'
      ||typeof value.singleCommand!=='boolean'||!diagnostic(value.uncertainty)||!diagnostic(value.unsupported))return false;
  for(const call of value.calls) {
    if(!isObject(call)||!finite(call.line)||!finite(call.start)||!finite(call.headEnd)||!finite(call.end)
        ||!isList(call.words)||!call.words.every(word=>word===null||typeof word==='string'))return false;
  }
  return value.writes.every(write=>isObject(write)&&finite(write.line)&&(write.path===null||typeof write.path==='string'));
}

const inspector = String.raw`
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.UTF8Encoding]::new($false)
$PSModuleAutoLoadingPreference = 'None'
Microsoft.PowerShell.Core\Import-Module -Name ([IO.Path]::Combine($PSHOME, 'Modules', 'Microsoft.PowerShell.Utility'))
$source = [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String([Console]::In.ReadToEnd()))
$tokens = $null
$errors = $null
$tree = [System.Management.Automation.Language.Parser]::ParseInput($source, [ref]$tokens, [ref]$errors)
$calls = [Collections.Generic.List[object]]::new()
$writes = [Collections.Generic.List[object]]::new()
$unsupported = $null
$unknownInvocation = if ($null -ne $tree.ScriptRequirements) { 1 } else { 0 }
$allowed = @(
  'ScriptBlockAst', 'NamedBlockAst', 'PipelineAst', 'PipelineChainAst', 'CommandAst',
  'CommandParameterAst', 'StringConstantExpressionAst', 'ExpandableStringExpressionAst',
  'ConstantExpressionAst', 'IfStatementAst', 'StatementBlockAst', 'ParenExpressionAst',
  'CommandExpressionAst', 'ArrayLiteralAst', 'MemberExpressionAst'
)

function Read-Literal($element) {
  if ($element -is [System.Management.Automation.Language.StringConstantExpressionAst] -or
      $element -is [System.Management.Automation.Language.ConstantExpressionAst] -or
      ($element -is [System.Management.Automation.Language.ExpandableStringExpressionAst] -and
       $element.NestedExpressions.Count -eq 0)) { return [string]$element.Value }
}

function Add-Argument($words, $element) {
  if ($element -is [System.Management.Automation.Language.ArrayLiteralAst]) {
    foreach ($item in $element.Elements) { Add-Argument $words $item }
  } else {
    $words.Add((Read-Literal $element))
  }
}

foreach ($entry in $tree.FindAll({param($item) $true}, $true)) {
  $type = $entry.GetType().Name
  if ($type -notin $allowed -and !$unsupported -and $type -ne 'FileRedirectionAst') {
    if ($type -in @('VariableExpressionAst', 'SubExpressionAst', 'InvokeMemberExpressionAst')) {
      $unsupported = @{ kind = 'dynamic'; message = 'PowerShell 动态表达式需要授权'; line = $entry.Extent.StartLineNumber }
    } else {
      $unsupported = @{ kind = 'unsupported'; message = 'PowerShell 结构需要授权（' + $type + '）'; line = $entry.Extent.StartLineNumber }
    }
  }
  if ($type -eq 'CommandAst') {
    $words = [Collections.Generic.List[object]]::new()
    $words.Add($entry.GetCommandName())
    if ($entry.InvocationOperator.ToString() -ne 'Unknown') {
      if (!$unsupported) {
        $unsupported = @{ kind = 'dynamic'; message = 'PowerShell 间接调用需要授权'; line = $entry.Extent.StartLineNumber }
      }
      if ($entry.InvocationOperator.ToString() -eq 'Dot') { $unknownInvocation = $entry.Extent.StartLineNumber }
    }
    foreach ($element in $entry.CommandElements | Microsoft.PowerShell.Utility\Select-Object -Skip 1) {
      if ($element -is [System.Management.Automation.Language.CommandParameterAst]) {
        $parameter = '-' + $element.ParameterName
        $boolean = $element.Argument -is [System.Management.Automation.Language.VariableExpressionAst] -and
          $element.Argument.VariablePath.UserPath -in @('true', 'false')
        if ($boolean -and $element.Argument.VariablePath.UserPath -eq 'false') {
          $words.Add($parameter + ':$false')
        } else {
          $words.Add($parameter)
          if ($null -ne $element.Argument -and -not $boolean) { Add-Argument $words $element.Argument }
        }
      } else {
        Add-Argument $words $element
      }
    }
    $calls.Add(@{
      words = $words.ToArray()
      line = $entry.Extent.StartLineNumber
      start = $entry.CommandElements[0].Extent.StartOffset
      headEnd = $entry.CommandElements[0].Extent.EndOffset
      end = $entry.Extent.EndOffset
    })
  }
  if ($type -eq 'FileRedirectionAst') {
    $writes.Add(@{ path = (Read-Literal $entry.Location); line = $entry.Extent.StartLineNumber })
  }
  if ($type -eq 'InvokeMemberExpressionAst' -or
      ($type -eq 'UsingStatementAst' -and $entry.UsingStatementKind.ToString() -ne 'Namespace')) {
    $unknownInvocation = $entry.Extent.StartLineNumber
  }
}

$first = if ($tree.EndBlock.Statements.Count) { $tree.EndBlock.Statements[0] }
$single = $tree.EndBlock.Statements.Count -eq 1 -and
  $first -is [System.Management.Automation.Language.PipelineAst] -and
  $first.PipelineElements.Count -eq 1 -and
  $first.PipelineElements[0] -is [System.Management.Automation.Language.CommandAst] -and $calls.Count -eq 1
$finding = @{
  calls = $calls.ToArray(); writes = $writes.ToArray(); singleCommand = $single
  checkedStructure = !$unsupported -and !$errors.Count -and !$unknownInvocation -and !$writes.Count
}
if ($unsupported) { $finding.unsupported = $unsupported }
if ($errors.Count) {
  $finding.uncertainty = @{ kind = 'syntax'; message = 'PowerShell 语法有误。' + $errors[0].Message; line = $errors[0].Extent.StartLineNumber }
} elseif ($unknownInvocation) {
  $finding.uncertainty = @{ kind = 'dynamic'; message = 'PowerShell 命令包含需要核实的调用或依赖加载'; line = $unknownInvocation }
}
[Console]::WriteLine((Microsoft.PowerShell.Utility\ConvertTo-Json -InputObject $finding -Depth 6 -Compress))
`;

const parserArguments = ['-NoLogo', '-NoProfile', '-NonInteractive', '-EncodedCommand',
  Buffer.from(inspector, 'utf16le').toString('base64')];

export async function parsePowerShell(processes: Pick<ProcessEnvironment, 'spawn'>, shell: ShellLaunch, source: string,
  signal: AbortSignal): Promise<NativeShellSyntax> {
  // Windows PowerShell 5.1 can take over ten seconds to cold-start under emulation.
  const timer = AbortSignal.timeout(process.platform === 'win32' ? 20_000 : 6000);
  const deadline = AbortSignal.any([signal, timer]);
  const child = processes.spawn(shell.path, parserArguments, {
    cwd: dirname(shell.path), env: shell.env, signal: deadline, windowsHide: true,
    stdio: ['pipe', 'pipe', 'ignore'],
  });
  return new Promise((resolve, reject) => {
    const output: Buffer[] = [];
    let bytes = 0;
    child.stdout.on('data', (chunk: Buffer) => {
      bytes += chunk.length;
      if (bytes > 2_000_000) {
        child.kill();
        reject(new Error('PowerShell 语法检查结果过大'));
      } else output.push(chunk);
    });
    const fail = (error: Error) => reject(timer.aborted && !signal.aborted
      ? new Error('PowerShell 语法检查超时') : error);
    child.on('error', fail);
    child.stdin.on('error', fail);
    child.once('close', code => {
      if (code !== 0) { reject(new Error('PowerShell 语法检查失败')); return }
      try {
        const syntax:unknown=JSON.parse(Buffer.concat(output).toString('utf8'));
        if(!isSyntax(syntax))throw new Error('PowerShell 语法检查结果无效');
        resolve(syntax);
      }
      catch (error) { reject(error) }
    });
    child.stdin.end(Buffer.from(source, 'utf8').toString('base64'));
  });
}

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
import { itemAt } from '@mokrew/contracts/field-values';
import { spawnSync } from 'node:child_process';
import { join } from 'node:path';

interface ProcessInfo {
  pid: number;
  parent: number;
  tty: string;
  started: string;
}

function unixTerminal(): string | undefined {
  const result = spawnSync('/bin/ps', ['-x', '-o', 'pid=', '-o', 'ppid=', '-o', 'tty=', '-o', 'lstart='], {
    encoding: 'utf8', stdio: ['ignore', 'pipe', 'ignore'], timeout: 2000, env: { ...process.env, LC_ALL: 'C', TZ: 'UTC' },
  });
  if (result.status !== 0) return undefined;
  const processes = new Map<number, ProcessInfo>();
  for (const line of result.stdout.split('\n')) {
    const fields = line.match(/^\s*(\d+)\s+(\d+)\s+(\S+)\s+(.+?)\s*$/u);
    if (!fields) continue;
    const pid = Number(fields[1]);
    processes.set(pid, { pid, parent: Number(fields[2]), tty: itemAt(fields, 3), started: itemAt(fields, 4) });
  }

  let owner = processes.get(process.pid);
  if (!owner || /^\?+$/u.test(owner.tty) || owner.tty === '-') {
    const parent = processes.get(process.ppid);
    return parent && JSON.stringify(['parent', parent.pid, parent.started]);
  }
  // Walk to the shell that owns this terminal, including when the command's streams are redirected.
  let parent = processes.get(owner.parent);
  while (parent?.tty === owner.tty && parent.pid !== owner.pid) {
    owner = parent;
    parent = processes.get(owner.parent);
  }
  return JSON.stringify(['tty', owner.tty, owner.pid, owner.started]);
}

const consoleOwner = `
  Add-Type -Name NativeConsole -Namespace Mokrew -MemberDefinition '
    [DllImport("kernel32.dll")]
    public static extern uint GetConsoleProcessList([Out] uint[] processes, uint count);
  '
  $list = [uint32[]]::new(16)
  $count = [Mokrew.NativeConsole]::GetConsoleProcessList($list, $list.Length)
  while ($count -gt $list.Length) {
    $list = [uint32[]]::new($count)
    $count = [Mokrew.NativeConsole]::GetConsoleProcessList($list, $list.Length)
  }
  if ($count -eq 0) { exit }
  $attached = foreach ($attachedId in $list[0..($count - 1)]) {
    $item = Get-Process -Id $attachedId -ErrorAction SilentlyContinue
    try {
      if ($item -and $attachedId -ne $PID) {
        [pscustomobject]@{ Id = $attachedId; Start = $item.StartTime.ToUniversalTime().Ticks }
      }
    } catch {}
  }
  $owner = $attached | Sort-Object Start, Id | Select-Object -First 1
  if ($owner) { "{0}/{1}" -f $owner.Id, $owner.Start }
`;

function windowsTerminal(): string | undefined {
  const powershell = join(process.env.SystemRoot ?? 'C:\\Windows', 'System32', 'WindowsPowerShell', 'v1.0', 'powershell.exe');
  const result = spawnSync(powershell, ['-NoLogo', '-NoProfile', '-NonInteractive', '-Command', consoleOwner], {
    encoding: 'utf8', stdio: ['ignore', 'pipe', 'ignore'], timeout: 3500,
  });
  const owner = result.status === 0 ? result.stdout.trim() : '';
  if (/^\d+\/\d+$/u.test(owner)) return 'console:' + owner;
  const session = process.env.WT_SESSION?.trim();
  return session && 'windows-terminal:' + session;
}

export function terminalContext(): string {
  const named = process.env.MOKREW_CLI_CONTEXT?.trim();
  if (named) return 'named:' + named;
  const terminal = process.platform === 'win32' ? windowsTerminal() : unixTerminal();
  return terminal ?? 'parent:' + process.ppid;
}

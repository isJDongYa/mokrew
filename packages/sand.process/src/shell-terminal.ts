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
import { randomUUID } from 'node:crypto';
import { accessSync, constants, mkdtempSync, renameSync, rmSync, unlinkSync, writeFileSync } from 'node:fs';
import { homedir, tmpdir } from 'node:os';
import { basename, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import type { ShellKind, ShellLaunch } from '@mokrew/contracts/programs';

const shQuote = (value: string) => "'" + value.replaceAll("'", "'\\''") + "'";
const psQuote = (value: string) => "'" + value.replaceAll("'", "''") + "'";
const sourceIfPresent = (file: string) => '[ ! -r ' + shQuote(file) + ' ] || . ' + shQuote(file) + '\n';
const runner = fileURLToPath(new URL('./terminal-command.js', import.meta.url));

export async function supportsPty(): Promise<boolean> {
  try {
    if (process.platform === 'linux') accessSync('/dev/ptmx', constants.R_OK | constants.W_OK);
    return typeof (await import('node-pty')).spawn === 'function';
  } catch { return false }
}

export async function openShellTerminal(launch: ShellLaunch, kind: ShellKind, cwd: string, cols = 80, rows = 24) {
  const directory = mkdtempSync(join(tmpdir(), 'mokrew-shell-'));
  const marker = '\x1b]777;Mokrew;' + randomUUID() + ';';
  const env = { ...launch.env, TERM: 'xterm-256color', COLORTERM: 'truecolor' };
  const shell = basename(launch.path).toLowerCase().replace(/\.exe$/u, '');
  let args: string[] = [];
  // Only one job can own the foreground. Publish its plan atomically, then
  // wake the prompt hook with an empty line. Never evaluate source as hook code.
  const ticket = join(directory, 'next.json');
  const history = join(directory, 'command');
  const command = [process.execPath, runner, ticket];
  const launchRunner = 'ELECTRON_RUN_AS_NODE=1 NODE_OPTIONS= NODE_PATH= ' + command.map(shQuote).join(' ');
  const pending = '[ -f ' + shQuote(ticket) + ' ]';
  // A nonempty blank submission lets history -s replace just the blank on
  // Bash 3.2. An empty submission can instead replace the last human entry.
  const trigger = shell === 'bash' || shell === 'sh' ? ' \r' : '\r';
  const ready = 'command printf "%s%s\\a" ' + shQuote(marker + 'cwd;') + ' "$PWD"';
  const prompt = (remember: string, announce = ready) =>
    '__mokrew_ready() {\n'
    + '  if ' + pending + '; then\n'
    + '    ' + remember + '\n'
    + '    ' + launchRunner + '\n'
    + '  fi\n  ' + announce + '\n}\n';
  // Newer Bash appends history -s instead of replacing the blank trigger.
  // Ignore that exact blank without dropping the user's commands with leading spaces.
  const bashHook = 'if [ "${BASH_VERSINFO[0]}" -ge 4 ]; then HISTIGNORE=" ${HISTIGNORE:+:}${HISTIGNORE-}"; fi\n'
    + prompt('builtin history -s -- "$(< ' + shQuote(history) + ')"')
    + 'if [[ "$(declare -p PROMPT_COMMAND 2>/dev/null)" == "declare -a "* ]]; then\n'
    + '  PROMPT_COMMAND+=(__mokrew_ready)\n'
    + 'elif [ -n "$PROMPT_COMMAND" ]; then\n'
    + '  PROMPT_COMMAND="$PROMPT_COMMAND"$\'\\n\'__mokrew_ready\n'
    + 'else\n  PROMPT_COMMAND=__mokrew_ready\nfi\n';
  const dispose = () => rmSync(directory, { recursive: true, force: true });
  try {
    if (kind === 'powershell') {
      const setup = [
        '[Console]::OutputEncoding = [Text.UTF8Encoding]::new($false)',
        '$global:MokrewPreviousPrompt = (Get-Item Function:prompt).ScriptBlock',
        'function global:prompt {',
        'if ([IO.File]::Exists(' + psQuote(ticket) + ')) {',
        '  if ("Microsoft.PowerShell.PSConsoleReadLine" -as [type]) {',
        '    [Microsoft.PowerShell.PSConsoleReadLine]::AddToHistory([IO.File]::ReadAllText(' + psQuote(history) + '))',
        '  }',
        '  $old = $env:ELECTRON_RUN_AS_NODE; $nodeOptions = $env:NODE_OPTIONS; $nodePath = $env:NODE_PATH',
        '  $env:ELECTRON_RUN_AS_NODE = "1"; $env:NODE_OPTIONS = $null; $env:NODE_PATH = $null',
        '  try { Start-Process -Wait -NoNewWindow -FilePath ' + psQuote(process.execPath)
          + ' -ArgumentList ' + psQuote('"' + runner + '" "' + ticket + '"') + ' }',
        '  finally { $env:ELECTRON_RUN_AS_NODE = $old; $env:NODE_OPTIONS = $nodeOptions; $env:NODE_PATH = $nodePath }',
        '}',
        '[Console]::Write(' + psQuote(marker + 'cwd;')
          + ' + $ExecutionContext.SessionState.Path.CurrentFileSystemLocation.Path + [char]7); & $global:MokrewPreviousPrompt }',
      ].join('\n');
      args = ['-NoLogo', '-NoExit', '-EncodedCommand', Buffer.from(setup, 'utf16le').toString('base64')];
    } else if (kind === 'cmd') {
      Object.assign(env, { PROMPT: marker.replace('\x1b', '$E') + 'cwd;$P\x07$P$G ', MOKREW_TERMINAL_EXEC: process.execPath,
        MOKREW_TERMINAL_RUNNER: runner, MOKREW_TERMINAL_JOBS: directory });
      args = ['/d', '/v:off', '/k', 'chcp 65001 >nul'];
    } else if (shell === 'zsh') {
      const dot = launch.env.ZDOTDIR ?? launch.env.HOME ?? homedir();
      Object.assign(env, { ZDOTDIR: directory });
      writeFileSync(join(directory, '.zshenv'), sourceIfPresent(join(dot, '.zshenv')) + 'ZDOTDIR=' + shQuote(directory) + '\n');
      writeFileSync(join(directory, '.zshrc'), 'ZDOTDIR=' + shQuote(dot) + '\n' + sourceIfPresent(join(dot, '.zshrc'))
        // precmd runs before prompt expansion and before ZLE takes the tty
        // out of canonical mode. A control key sent then can be eaten by the
        // line discipline. Only signal once for the primary editable line.
        + 'autoload -Uz add-zsh-hook add-zle-hook-widget\n'
        + '__mokrew_line_init() {\n'
        + '  if [[ $CONTEXT == start && -n ${__mokrew_prompt_pending-} ]]; then\n'
        + '    unset __mokrew_prompt_pending\n    ' + ready + '\n  fi\n}\n'
        + 'if add-zle-hook-widget line-init __mokrew_line_init; then __mokrew_zle=1; fi\n'
        + prompt('builtin print -rs -- "$(< ' + shQuote(history) + ')"',
          'if [[ -o zle && -n ${__mokrew_zle-} ]]; then __mokrew_prompt_pending=1; else ' + ready + '; fi')
        + 'add-zsh-hook precmd __mokrew_ready\n');
      args = ['-i'];
    } else if (shell === 'bash') {
      const rc = join(directory, 'bashrc');
      writeFileSync(rc, sourceIfPresent(join(launch.env.HOME ?? homedir(), '.bashrc')) + bashHook);
      args = ['--rcfile', rc, '-i'];
    } else if (shell === 'fish') {
      args = ['--init-command', 'functions -c fish_prompt __mokrew_previous_prompt; function fish_prompt; '
        + 'if test -f ' + shQuote(ticket) + '; '
        + 'builtin history append -- (string collect < ' + shQuote(history) + ') 2>/dev/null; '
        + 'set -lx ELECTRON_RUN_AS_NODE 1; set -lx NODE_OPTIONS ""; set -lx NODE_PATH ""; '
        + command.map(shQuote).join(' ') + ' >&2; end; '
        + ready + '; __mokrew_previous_prompt; end', '-i'];
    } else {
      const rc = join(directory, 'profile');
      const posixHook = '__mokrew_ready() { if ' + pending + '; then ' + launchRunner + ' >&2; fi; ' + ready + '; }\n'
        + 'PS1=\'$(__mokrew_ready)\'"${PS1:-\\$ }"\n';
      const bashrc = join(directory, 'bashrc');
      writeFileSync(bashrc, bashHook);
      writeFileSync(rc, (launch.env.ENV ? sourceIfPresent(launch.env.ENV) : '')
        + 'if [ -n "$BASH_VERSION" ]; then . ' + shQuote(bashrc) + '; else\n' + posixHook + 'fi\n');
      Object.assign(env, { ENV: rc });
      args = ['-i'];
    }
    const { spawn } = await import('node-pty');
    const pty = spawn(launch.path, args, { cwd, env, cols, rows, name: 'xterm-256color' });
    return {
      pty, marker,
      run(id: string, command: ShellLaunch, cwd: string, source: string, inherit: boolean) {
        // CMD lacks a programmable prompt hook. Keep its one-use launch path
        // so recalling a past invocation cannot consume a different plan.
        const plan = kind === 'cmd' ? join(directory, id + '.json') : ticket;
        const file = join(directory, 'next.tmp');
        const cancel = () => {
          for (const path of [plan, history, file, plan + '.drain']) {
            try { unlinkSync(path) }
            catch (error) { if (!(error instanceof Error && 'code' in error && error.code === 'ENOENT')) throw error }
          }
        };
        try {
          // The runner waits for its own PTY reader, never for a key on stdin.
          if (process.platform === 'win32') writeFileSync(plan + '.drain', '', { flag: 'wx', mode: 0o600 });
          if (kind !== 'cmd') writeFileSync(history, source, { flag: 'wx', mode: 0o600 });
          writeFileSync(file, JSON.stringify({ ...command, cwd, id, marker, inherit }), { flag: 'wx', mode: 0o600 });
          renameSync(file, plan);
          pty.write(kind === 'cmd'
            ? 'set "ELECTRON_RUN_AS_NODE=1" & "%MOKREW_TERMINAL_EXEC%" "%MOKREW_TERMINAL_RUNNER%"'
              + ' "%MOKREW_TERMINAL_JOBS%\\' + basename(plan) + '" & set "ELECTRON_RUN_AS_NODE="\r'
            : trigger);
        } catch (error) { cancel(); throw error }
        return cancel;
      },
      dispose,
    };
  } catch (error) {
    dispose();
    throw error;
  }
}

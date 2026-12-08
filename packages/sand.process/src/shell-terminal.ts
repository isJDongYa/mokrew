import { randomUUID } from 'node:crypto';
import { mkdtempSync, rmSync, unlinkSync, writeFileSync } from 'node:fs';
import { homedir, tmpdir } from 'node:os';
import { basename, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import type { ShellKind, ShellLaunch } from '@mokrew/contracts/programs';

const shQuote = (value: string) => "'" + value.replaceAll("'", "'\\''") + "'";
const psQuote = (value: string) => "'" + value.replaceAll("'", "''") + "'";
const sourceIfPresent = (file: string) => '[ ! -r ' + shQuote(file) + ' ] || . ' + shQuote(file) + '\n';
const runner = fileURLToPath(new URL('./terminal-command.js', import.meta.url));

export async function openShellTerminal(launch: ShellLaunch, kind: ShellKind, cwd: string, cols = 80, rows = 24) {
  const directory = mkdtempSync(join(tmpdir(), 'mokrew-shell-'));
  const marker = '\x1b]777;Mokrew;' + randomUUID() + ';';
  const env = { ...launch.env, TERM: 'xterm-256color', COLORTERM: 'truecolor' };
  const shell = basename(launch.path).toLowerCase().replace(/\.exe$/u, '');
  let args: string[] = [];
  let commandText = (file: string) => 'ELECTRON_RUN_AS_NODE=1 NODE_OPTIONS= NODE_PATH= '
    + [process.execPath, runner, file].map(shQuote).join(' ');
  const ready = 'command printf "%s%s\\a" ' + shQuote(marker + 'cwd;') + ' "$PWD"';
  const dispose = () => rmSync(directory, { recursive: true, force: true });
  try {
    if (kind === 'powershell') {
      const setup = [
        '[Console]::OutputEncoding = [Text.UTF8Encoding]::new($false)',
        '$global:MokrewPreviousPrompt = (Get-Item Function:prompt).ScriptBlock',
        'function global:prompt { [Console]::Write(' + psQuote(marker + 'cwd;')
          + ' + $ExecutionContext.SessionState.Path.CurrentFileSystemLocation.Path + [char]7); & $global:MokrewPreviousPrompt }',
      ].join('\n');
      args = ['-NoLogo', '-NoExit', '-EncodedCommand', Buffer.from(setup, 'utf16le').toString('base64')];
      commandText = file => "& { $old = $env:ELECTRON_RUN_AS_NODE; $nodeOptions = $env:NODE_OPTIONS; $nodePath = $env:NODE_PATH; "
        + "$env:ELECTRON_RUN_AS_NODE = '1'; $env:NODE_OPTIONS = $null; $env:NODE_PATH = $null; try { & "
        + [process.execPath, runner, file].map(psQuote).join(' ')
        + ' } finally { $env:ELECTRON_RUN_AS_NODE = $old; $env:NODE_OPTIONS = $nodeOptions; $env:NODE_PATH = $nodePath } }';
    } else if (kind === 'cmd') {
      Object.assign(env, { PROMPT: marker.replace('\x1b', '$E') + 'cwd;$P\x07$P$G ', MOKREW_TERMINAL_EXEC: process.execPath,
        MOKREW_TERMINAL_RUNNER: runner, MOKREW_TERMINAL_JOBS: directory });
      args = ['/d', '/v:off', '/k', 'chcp 65001 >nul'];
      commandText = file => 'set "ELECTRON_RUN_AS_NODE=1" & "%MOKREW_TERMINAL_EXEC%" "%MOKREW_TERMINAL_RUNNER%"'
        + ' "%MOKREW_TERMINAL_JOBS%\\' + basename(file) + '" & set "ELECTRON_RUN_AS_NODE="';
    } else if (shell === 'zsh') {
      const dot = launch.env.ZDOTDIR ?? launch.env.HOME ?? homedir();
      Object.assign(env, { ZDOTDIR: directory });
      writeFileSync(join(directory, '.zshenv'), sourceIfPresent(join(dot, '.zshenv')) + 'ZDOTDIR=' + shQuote(directory) + '\n');
      writeFileSync(join(directory, '.zshrc'), 'ZDOTDIR=' + shQuote(dot) + '\n' + sourceIfPresent(join(dot, '.zshrc'))
        + 'autoload -Uz add-zsh-hook\n__mokrew_ready() { ' + ready + '; }\nadd-zsh-hook precmd __mokrew_ready\n');
      args = ['-i'];
    } else if (shell === 'bash') {
      const rc = join(directory, 'bashrc');
      writeFileSync(rc, sourceIfPresent(join(launch.env.HOME ?? homedir(), '.bashrc'))
        + '__mokrew_ready() { ' + ready + '; }\n'
        + 'if [[ "$(declare -p PROMPT_COMMAND 2>/dev/null)" == "declare -a "* ]]; then\n'
        + '  PROMPT_COMMAND+=(__mokrew_ready)\n'
        + 'elif [ -n "$PROMPT_COMMAND" ]; then\n'
        + '  PROMPT_COMMAND="$PROMPT_COMMAND"$\'\\n\'__mokrew_ready\n'
        + 'else\n  PROMPT_COMMAND=__mokrew_ready\nfi\n');
      args = ['--rcfile', rc, '-i'];
    } else if (shell === 'fish') {
      args = ['--init-command', 'functions -c fish_prompt __mokrew_previous_prompt; function fish_prompt; '
        + ready + '; __mokrew_previous_prompt; end', '-i'];
      commandText = file => 'begin; set -lx ELECTRON_RUN_AS_NODE 1; set -lx NODE_OPTIONS ""; set -lx NODE_PATH ""; '
        + [process.execPath, runner, file].map(shQuote).join(' ') + '; end';
    } else {
      const rc = join(directory, 'profile');
      writeFileSync(rc, (launch.env.ENV ? sourceIfPresent(launch.env.ENV) : '')
        + 'PS1=' + shQuote('$(' + ready + ')') + '"${PS1:-\\$ }"\n');
      Object.assign(env, { ENV: rc });
      args = ['-i'];
    }
    const { spawn } = await import('node-pty');
    const pty = spawn(launch.path, args, { cwd, env, cols, rows, name: 'xterm-256color' });
    return {
      pty, marker,
      run(id: string, command: ShellLaunch, cwd: string, source: string, inherit: boolean) {
        const file = join(directory, id + '.json');
        const cancel = () => {
          try { unlinkSync(file) }
          catch (error) { if ((error as NodeJS.ErrnoException).code !== 'ENOENT') throw error }
        };
        writeFileSync(file, JSON.stringify({ ...command, cwd, source, id, marker, inherit }), { flag: 'wx', mode: 0o600 });
        try { pty.write(commandText(file) + '\r') }
        catch (error) { cancel(); throw error }
        return cancel;
      },
      dispose,
    };
  } catch (error) {
    dispose();
    throw error;
  }
}

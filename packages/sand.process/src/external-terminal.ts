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
import { spawn } from 'node:child_process';
import { accessSync, constants, existsSync, mkdtempSync, rmSync, statSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { delimiter, isAbsolute, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

export type TerminalPlacement = 'window' | 'tab' | 'pane';
export interface TerminalApplication {
  id: string;
  name: string;
  placements: readonly TerminalPlacement[];
  path: string;
}

function executable(name: string): string | undefined {
  for (const directory of (process.env.PATH ?? '').split(delimiter)) {
    if (!isAbsolute(directory)) continue;
    const path = join(directory, name);
    try {
      accessSync(path, process.platform === 'win32' ? constants.F_OK : constants.X_OK);
      if (statSync(path).isFile()) return path;
    } catch { /* Continue checking the installed applications. */ }
  }
  return undefined;
}

export function terminalApplications(): TerminalApplication[] {
  const graphical = process.env.MOKREW_HEADLESS !== '1' && !(process.env.SSH_CONNECTION && process.platform !== 'linux');
  if (process.platform === 'darwin') {
    const path = '/System/Applications/Utilities/Terminal.app';
    try {
      return graphical && existsSync(path) && statSync('/dev/console').uid === process.getuid?.()
        ? [{ id: 'mac-terminal', name: 'Terminal', placements: ['window'], path }] : [];
    } catch { return [] }
  }
  if (process.platform === 'win32') {
    const path = graphical && executable('wt.exe');
    return path ? [{ id: 'windows-terminal', name: 'Windows Terminal', placements: ['window', 'tab', 'pane'], path }] : [];
  }
  if (process.platform !== 'linux') return [];
  const applications: TerminalApplication[] = [];
  const display = process.env.DISPLAY?.match(/^:(\d+)(?:\.\d+)?$/u);
  const wayland = process.env.WAYLAND_DISPLAY;
  const socket = (path: string) => { try { return statSync(path).isSocket() } catch { return false } };
  const hasX = display ? socket('/tmp/.X11-unix/X' + display[1]) : Boolean(process.env.DISPLAY && process.env.SSH_CONNECTION);
  const hasWayland = wayland && socket(isAbsolute(wayland) ? wayland : join(process.env.XDG_RUNTIME_DIR ?? '', wayland));
  if (graphical && (hasX || hasWayland)) {
    for (const [id, name] of [['gnome-terminal', 'GNOME Terminal'], ['konsole', 'Konsole'],
      ['xfce4-terminal', 'Xfce Terminal'], ['x-terminal-emulator', 'Terminal'], ['xterm', 'XTerm']] as const) {
      const path = executable(id);
      if (path) applications.push({ id, name, placements: ['window'], path });
    }
  }
  const tmux = process.env.TMUX?.split(',')[0];
  const path = tmux && socket(tmux) ? executable('tmux') : undefined;
  if (path) applications.push({ id: 'tmux', name: 'tmux', placements: ['tab', 'pane'], path });
  return applications;
}

const shQuote = (value: string) => "'" + value.replaceAll("'", "'\\''") + "'";
const batchQuote = (value: string) => '"' + value.replaceAll('%', '%%') + '"';

export async function launchExternalTerminal(application: TerminalApplication, input: {
  ticket: string; directory: string; placement: TerminalPlacement; windowId?: string; title: string;
}): Promise<() => void> {
  const { id, path } = application;
  const cli = fileURLToPath(new URL('../../../../cli.js', import.meta.url));
  if (!existsSync(cli)) throw new Error('找不到当前 Mokrew 的命令行入口');
  const directory = mkdtempSync(join(tmpdir(), 'mokrew-attach-'));
  const release = () => rmSync(directory, { force: true, recursive: true });
  const args = [process.execPath, cli, '--terminal-attach', input.ticket];
  const file = join(directory, process.platform === 'win32' ? 'Mokrew.cmd' : 'Mokrew.command');
  try {
    if (process.platform === 'win32') {
      writeFileSync(file, ['@echo off', 'setlocal DisableDelayedExpansion', 'chcp 65001 >nul',
        'set "ELECTRON_RUN_AS_NODE=1"', 'set "MOKREW_DATA_DIR=' + input.directory.replaceAll('%', '%%') + '"',
        args.map(batchQuote).join(' '), ''].join('\r\n'));
    } else {
      writeFileSync(file, '#!/bin/sh\nexport ELECTRON_RUN_AS_NODE=1\nexport MOKREW_DATA_DIR='
        + shQuote(input.directory) + '\nexec ' + args.map(shQuote).join(' ') + '\n', { mode: 0o700 });
    }
    const tmux = process.env.TMUX?.split(',')[0];
    if (id === 'tmux' && !tmux) throw new Error('tmux socket is unavailable');
    const launch = process.platform === 'darwin' ? { path: '/usr/bin/open', args: ['-a', path, file] }
      : process.platform === 'win32' ? { path, args: [...(input.windowId ? ['-w', input.windowId] : []), input.placement === 'pane' ? 'split-pane' : 'new-tab',
        '--title', input.title, resolve(process.env.SystemRoot ?? 'C:\\Windows', 'System32/cmd.exe'), '/d', '/c', file] }
      : id === 'tmux' && tmux ? { path, args: ['-S', tmux,
        input.placement === 'pane' ? 'split-window' : 'new-window', shQuote(file)] }
      : { path, args: id === 'gnome-terminal' ? ['--', file] : ['-e', file] };
    await new Promise<void>((ready, reject) => {
      const child = spawn(launch.path, launch.args, { stdio: 'ignore', detached: true, windowsHide: true });
      child.once('error', reject);
      child.once('spawn', () => { child.unref(); ready() });
    });
    return release;
  } catch (error) {
    release();
    throw error;
  }
}

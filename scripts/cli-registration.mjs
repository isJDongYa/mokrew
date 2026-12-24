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
import { execFileSync } from 'node:child_process';
import { existsSync, lstatSync, mkdirSync, readdirSync, readFileSync, readlinkSync, realpathSync, renameSync, rmSync, symlinkSync, writeFileSync } from 'node:fs';
import { homedir, userInfo } from 'node:os';
import { basename, delimiter, dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

export const cliNames = ['mokrew', 'mk'];
export const commandMarker = 'Managed by Mokrew. CLI entry.';

export const commandFile = name => process.platform === 'win32' ? name + '.cmd' : name;
export const shellQuote = value => "'" + value.replaceAll("'", "'\"'\"'") + "'";

export function windowsCommand(target, setup = []) {
  if (process.platform !== 'win32') throw new Error('Windows CLI registration requires Windows');
  const codePage = '"%SystemRoot%\\System32\\chcp.com"';
  return ['@echo off', 'rem ' + commandMarker, 'setlocal DisableDelayedExpansion',
    'set "mokrew_codepage="',
    "for /f \"tokens=2 delims=:\" %%i in ('" + codePage + "') do set \"mokrew_codepage=%%i\"",
    codePage + ' 65001 >nul 2>&1',
    'set "mokrew_target=' + target.replaceAll('%', '%%') + '"',
    'if defined mokrew_codepage ' + codePage + ' %mokrew_codepage% >nul 2>&1',
    ...setup, '"%mokrew_target%" %*', ''].join('\r\n');
}

function launcher(target) {
  return process.platform === 'win32'
    ? windowsCommand(target)
    : '#!/bin/sh\n# ' + commandMarker + '\nexec ' + shellQuote(target) + ' "$@"\n';
}

function entry(file) {
  try { return lstatSync(file) } catch (error) { if (error.code !== 'ENOENT') throw error }
}

function write(file, value) {
  mkdirSync(dirname(file), { recursive: true });
  const temporary = join(dirname(file), '.mokrew-' + randomUUID());
  try {
    if (value.link !== undefined) symlinkSync(value.link, temporary);
    else writeFileSync(temporary, value.contents, { mode: value.mode, flag: 'wx' });
    renameSync(temporary, file);
  } finally { rmSync(temporary, { force: true }) }
}

function pathBlock(line) {
  return '\n# Mokrew command path\n' + line + '\n# End Mokrew command path\n';
}

function pathRegistrations(directory) {
  const shell = basename(userInfo().shell ?? process.env.SHELL ?? 'sh');
  const home = homedir();
  const exportPath = 'export PATH=' + shellQuote(directory) + ':"$PATH"';
  if (shell === 'zsh') return [[join(process.env.ZDOTDIR || home, '.zshrc'), exportPath]];
  if (shell === 'fish') {
    const file = join(process.env.XDG_CONFIG_HOME || join(home, '.config'), 'fish/conf.d/mokrew.fish');
    const value = "'" + directory.replaceAll('\\', '\\\\').replaceAll("'", "\\'") + "'";
    return [[file, 'fish_add_path --path ' + value]];
  }
  if (shell === 'bash') {
    const profiles = ['.bash_profile', '.bash_login', '.profile'].map(name => join(home, name));
    return [[join(home, '.bashrc'), exportPath], [profiles.find(existsSync) ?? profiles[2], exportPath]];
  }
  return [[join(home, '.profile'), exportPath]];
}

function addWindowsPath(directory) {
  const program = join(process.env.SystemRoot || 'C:\\Windows', 'System32/WindowsPowerShell/v1.0/powershell.exe');
  const command = [
    "$current = [Environment]::GetEnvironmentVariable('Path', 'User')",
    "if (($current -split ';') -notcontains $env:MOKREW_COMMAND_BIN) {",
    "  $updated = (@($current, $env:MOKREW_COMMAND_BIN) | Where-Object { $_ }) -join ';'",
    "  [Environment]::SetEnvironmentVariable('Path', $updated, 'User')",
    '}',
  ].join('\n');
  execFileSync(program, ['-NoProfile', '-NonInteractive', '-Command', command], {
    env: { ...process.env, MOKREW_COMMAND_BIN: directory }, windowsHide: true,
  });
}

export function registerCli(bundleBin) {
  return registerEntries(cliNames.map(name => {
    const target = resolve(bundleBin, commandFile(name));
    return { name, target, value: { contents: launcher(target), mode: 0o755 } };
  }));
}

function owned(file) {
  return entry(file)?.isFile() && readFileSync(file, 'utf8').split(/\r?\n/u)
    .some(line => line === (process.platform === 'win32' ? 'rem ' : '# ') + commandMarker);
}

export function registerEntries(commands) {
  const directory = join(homedir(), '.local', 'bin');
  const changes = [];
  for (const { name, target, value } of commands) {
    const file = join(directory, commandFile(name));
    if (!entry(target)?.isFile()) throw new Error('找不到命令入口 ' + target);
    const previous = entry(file);
    const oldLink = previous?.isSymbolicLink() ? readlinkSync(file) : undefined;
    const previousLauncher = oldLink === undefined ? file : resolve(dirname(file), oldLink);
    if (previous && !(value.link && oldLink !== undefined && previousLauncher === target) && !owned(previousLauncher)) {
      throw new Error('同名命令已存在 ' + file);
    }
    const old = oldLink !== undefined ? { link: oldLink }
      : previous ? { contents: readFileSync(file), mode: previous.mode } : undefined;
    changes.push({ file, old, value });
  }
  const addPath = process.platform !== 'win32' && !(process.env.PATH ?? '').split(delimiter).includes(directory);
  for (const [profile, line] of addPath ? pathRegistrations(directory) : []) {
    const file = existsSync(profile) ? realpathSync(profile) : profile;
    const old = existsSync(file) ? readFileSync(file, 'utf8') : undefined;
    if (old?.includes('# Mokrew command path')) continue;
    const mode = entry(file)?.mode ?? 0o600;
    changes.push({ file, old: old === undefined ? undefined : { contents: old, mode },
      value: { contents: (old ?? '') + pathBlock(line), mode } });
  }
  const written = [];
  try {
    for (const change of changes) {
      write(change.file, change.value);
      written.push(change);
    }
    if (process.platform === 'win32') addWindowsPath(directory);
  } catch (error) {
    for (const change of written.reverse()) {
      if (change.old === undefined) rmSync(change.file);
      else write(change.file, change.old);
    }
    throw error;
  }
  return directory;
}

function unregisterCli(bundleBin) {
  const directory = join(homedir(), '.local', 'bin');
  let removed = false;
  for (const name of cliNames) {
    const file = join(directory, commandFile(name));
    if (entry(file)?.isFile() && readFileSync(file, 'utf8') === launcher(resolve(bundleBin, commandFile(name)))) {
      rmSync(file);
      removed = true;
    }
  }
  // Other commands (including a separate development installation) can share this directory.
  if (!removed || process.platform === 'win32' || readdirSync(directory).length) return;
  for (const [file, line] of pathRegistrations(directory)) {
    const profile = entry(file);
    if (!profile?.isFile() || profile.nlink !== 1) continue;
    const original = readFileSync(file);
    const block = Buffer.from(pathBlock(line));
    const index = original.indexOf(block);
    if (index < 0 || index !== original.lastIndexOf(block)) continue;
    const contents = Buffer.concat([original.subarray(0, index), original.subarray(index + block.length)]);
    write(file, { contents, mode: profile.mode });
  }
}

function invokedDirectly() {
  if (!process.argv[1]) return false;
  try { return realpathSync(process.argv[1]) === realpathSync(fileURLToPath(import.meta.url)) }
  catch { return false }
}

if (invokedDirectly()) {
  try {
    const [action, bin] = process.argv.slice(2);
    if (action === 'install' && bin) registerCli(bin);
    else if (action === 'uninstall' && bin) unregisterCli(bin);
    else throw new Error('无效的命令注册操作');
  } catch (error) {
    process.stderr.write(String(error instanceof Error ? error.message : error) + '\n');
    process.exitCode = 1;
  }
}

import { writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { commandMarker, registerEntries, windowsCommand } from './cli-registration.mjs';

const developmentCommands = ['mokrewd', 'mkd'];

function shellLauncher(app, platform, development, onboarding) {
  const mac = platform === 'darwin';
  const executable = mac ? 'Contents/MacOS/mokrew' : 'mokrew';
  const cli = mac ? 'Contents/Resources/bin/mokrew' : 'bin/mokrew';
  return [
    '#!/bin/sh',
    '# ' + commandMarker,
    '# MOKREW_ONBOARDING: auto = first run, 1 = always show, 0 = skip',
    'set -eu',
    'command=${0##*/}',
    'script=$0',
    'while [ -L "$script" ]; do',
    '  link=$(readlink "$script")',
    '  case "$link" in',
    '    /*) script=$link ;;',
    '    *) script=$(dirname -- "$script")/$link ;;',
    '  esac',
    'done',
    'directory=$(CDPATH= cd -- "$(dirname -- "$script")" && pwd)',
    `bundle="$directory/${app}"`,
    ...(development ? [
      'export MOKREW_DATA_DIR="${MOKREW_DATA_DIR:-$HOME/.mokrew-dev}"',
      'export MOKREW_ACCOUNT_ORIGIN="${MOKREW_ACCOUNT_ORIGIN:-https://mokrew-site.jidon-j-chen.workers.dev}"',
      mac ? 'export MOKREW_DEFAULT_WORKSPACE_DIR="${MOKREW_DEFAULT_WORKSPACE_DIR:-$HOME/Documents/mokrew-dev}"'
        : 'export MOKREW_DEFAULT_WORKSPACE_DIR="${MOKREW_DEFAULT_WORKSPACE_DIR:-$HOME/mokrew-dev}"',
      `case "$command" in ${developmentCommands.join('|')}) exec "$bundle/${cli}" "$@" ;; esac`,
    ] : []),
    `export MOKREW_ONBOARDING="\${MOKREW_ONBOARDING:-${onboarding}}"`,
    'unset ELECTRON_RUN_AS_NODE',
    `exec "$bundle/${executable}" "$@"`,
    '',
  ].join('\n');
}

function windowsLauncher(app, development, onboarding) {
  return [
    '@echo off',
    'rem ' + commandMarker,
    'rem MOKREW_ONBOARDING: auto = first run, 1 = always show, 0 = skip',
    'setlocal DisableDelayedExpansion',
    `set "bundle=%~dp0${app}"`,
    ...(development ? [
      String.raw`if not defined MOKREW_DATA_DIR set "MOKREW_DATA_DIR=%USERPROFILE%\.mokrew-dev"`,
      'if not defined MOKREW_ACCOUNT_ORIGIN set "MOKREW_ACCOUNT_ORIGIN=https://mokrew-site.jidon-j-chen.workers.dev"',
      String.raw`if not defined MOKREW_DEFAULT_WORKSPACE_DIR set "MOKREW_DEFAULT_WORKSPACE_DIR=%USERPROFILE%\Documents\mokrew-dev"`,
      'if defined MOKREW_LAUNCH_CLI goto cli',
    ] : []),
    `if not defined MOKREW_ONBOARDING set "MOKREW_ONBOARDING=${onboarding}"`,
    'set "ELECTRON_RUN_AS_NODE="',
    String.raw`"%bundle%\mokrew.exe" %*`,
    'exit /b %errorlevel%',
    ...(development ? [':cli', 'set "MOKREW_LAUNCH_CLI="', String.raw`"%bundle%\bin\mokrew.cmd" %*`] : []),
    '',
  ].join('\r\n');
}

export function stageLocalLaunchers(directory, bundle, platform) {
  const extension = { darwin: 'command', win32: 'cmd', linux: 'sh' }[platform];
  return [
    { suffix: '', development: false, onboarding: 'auto' },
    { suffix: '-dev', development: true, onboarding: '0' },
    { suffix: '-dev-onboarding', development: true, onboarding: '1' },
  ].map(({ suffix, development, onboarding }) => {
    const file = join(directory, `start-mokrew${suffix}.${extension}`);
    const content = platform === 'win32' ? windowsLauncher(bundle, development, onboarding)
      : shellLauncher(bundle, platform, development, onboarding);
    writeFileSync(file, content, { mode: 0o755 });
    return file;
  });
}

export function registerDevelopmentCommands(launcher) {
  const target = resolve(launcher);
  const value = process.platform === 'win32'
    ? { mode: 0o755, contents: windowsCommand(target, ['set "MOKREW_LAUNCH_CLI=1"']) }
    : { link: target };
  return registerEntries(developmentCommands.map(name => ({ name, target, value })));
}

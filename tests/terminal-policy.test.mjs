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
import assert from 'node:assert/strict';
import { execFileSync, spawnSync } from 'node:child_process';
import * as fs from 'node:fs';
import { tmpdir } from 'node:os';
import { basename, join } from 'node:path';
import { test } from 'node:test';
import { setTimeout as delay } from 'node:timers/promises';
import { shellLaunch } from '../dist/tree/node_modules/@mokrew/sand.process/dist/programs.js';
import { openShellTerminal } from '../dist/tree/node_modules/@mokrew/sand.process/dist/shell-terminal.js';
import { approvalTargetLabel } from '../dist/tree/node_modules/@mokrew/contracts/dist/schema.js';
import { checkTerminalCommand } from '../dist/tree/node_modules/@mokrew/growth.terminals/dist/command-policy.js';
import { parseCmd } from '../dist/tree/node_modules/@mokrew/growth.terminals/dist/cmd-syntax.js';
import { checkNativeShell } from '../dist/tree/node_modules/@mokrew/growth.terminals/dist/native-shell-policy.js';
import { checkedGit, checkReadCommand } from '../dist/tree/node_modules/@mokrew/growth.terminals/dist/read-commands.js';
import { TerminalSession } from '../dist/tree/node_modules/@mokrew/growth.terminals/dist/terminal-session.js';
import { windowsGitRoots } from '../dist/tree/node_modules/@mokrew/growth.terminals/dist/windows-git.js';

const posix = process.platform !== 'win32';
const cmd = join(process.env.SystemRoot ?? 'C:\\Windows', 'System32', 'cmd.exe');
const defaultShell = posix ? '/bin/sh' : cmd;
const shells = posix ? ['/bin/sh', '/bin/bash', '/bin/zsh', '/bin/dash'].filter(path => fs.existsSync(path)) : [];
const locale = process.platform === 'darwin' ? 'en_US.UTF-8' : 'C.UTF-8';
const environment = { PATH: process.env.PATH, LANG: locale, LC_CTYPE: locale, TZ: 'UTC' };
const probe = (file, args, cwd, env, timeout) => spawnSync(file, args, { cwd, env, timeout }).status;
const flags = shell => basename(shell) === 'zsh' ? ['-f'] : basename(shell) === 'bash' ? ['--noprofile', '--norc'] : [];

test('a delayed shell prompt cannot mark a manually edited command line idle', async t => {
  const dir = fixture(t);
  let deliver;
  const marker = '\x1b]777;fixture;';
  const pty = { onData(receive) { deliver = receive }, onExit() {}, write() {}, kill() {} };
  const shell = { pty, marker, run() { return () => {} } };
  const session = new TerminalSession(shell, { shell: { path: 'fixture' } }, {}, undefined, dir,
    { presentation: 'dock' }, () => {}, path => path);
  t.after(() => session.release());
  const frame = message => deliver(marker + message + '\x07');
  const ready = () => frame('cwd;' + dir);
  const signal = new AbortController().signal;
  ready();
  session.write('\x0c');
  assert.equal(session.idle, true, 'redrawing an empty prompt leaves it available');
  const run = session.startRun({}, dir, 'echo done', { finish: () => ({ text: 'done' }) }, { readOnly: true });
  frame('start;' + run.id);
  frame('exit;' + run.id + ';0;');
  assert.equal((await session.runResult(run.id, 0, signal)).ok, true);
  session.write('echo draft');
  session.write('\x0c');
  ready(); // The previous command's prompt reached us after the user's keystrokes.
  assert.equal(session.idle, false);
  await assert.rejects(session.waitUntilReady(signal), /终端正在忙/u);
  session.write('\x03');
  const waiting = session.waitUntilReady(signal);
  ready();
  await waiting;
  assert.equal(session.idle, true);
  session.write('echo entered\rnext draft');
  ready();
  assert.equal(session.idle, false);
  session.write('\r');
  ready();
  assert.equal(session.idle, true);
});

for (const path of shells) {
  test('interactive ' + path + ' dispatches checked plans without typing the launcher', { timeout: 25_000 }, async t => {
    const cwd = fixture(t);
    if (basename(path) === 'bash') fs.writeFileSync(join(cwd, '.bashrc'), "PS1='test-shell> '\n");
    if (basename(path) === 'zsh') {
      // After precmd, a prompt may still be doing work while the tty interprets
      // Ctrl-R as reprint. Issue the search as soon as the shell signals ready.
      fs.writeFileSync(join(cwd, '.zshrc'), [
        'setopt promptsubst',
        "PROMPT='$(/bin/sleep 0.08)%~ %# '",
        'zle-line-init() { print -r -- "$CONTEXT" >> .prompt-log }',
        'zle -N zle-line-init',
      ].join('\n') + '\n');
    }
    const env = { ...environment, HOME: cwd, ZDOTDIR: cwd, TERM: 'xterm-256color', BASH_SILENCE_DEPRECATION_WARNING: '1' };
    const shell = await openShellTerminal({ path, args: [], env }, 'posix', cwd, 112, 32);
    const session = new TerminalSession(shell, { shell: { path } }, {}, undefined, cwd, { presentation: 'dock' }, () => {}, dir => dir);
    t.after(() => session.release());
    const signal = AbortSignal.timeout(20_000);
    const screen = async () => (await session.text(false, 32)).trimEnd();
    const expectLine = async suffix => {
      for (let i = 0; i < 150; i++) {
        if ((await screen()).endsWith(suffix)) return;
        await delay(15);
      }
      assert.fail('Expected ' + suffix + ' at cursor, got ' + JSON.stringify(await screen()));
    };
    const run = async (source, script = source) => {
      await session.waitUntilReady(signal);
      const chunks = [];
      const job = session.startRun({ path, args: ['-c', script], env }, cwd, source, {
        write: chunk => chunks.push(chunk), finish: () => ({ text: Buffer.concat(chunks).toString() }),
      }, { readOnly: true });
      const result = await session.runResult(job.id, 4500, signal);
      assert.equal(result.value.status, 'exited', JSON.stringify([result, await screen()]));
      assert.equal(result.ok, true, result.text);
      return result.text.trim();
    };
    await session.waitUntilReady(signal);
    if (basename(path) === 'zsh') {
      assert.equal(fs.readFileSync(join(cwd, '.prompt-log'), 'utf8'), 'start\n', 'existing editor hooks ran before ready');
    }
    session.write('echo human-first\r');
    await session.waitUntilReady(signal);
    const original = "echo 'agent-one 中文'";
    assert.equal(await run(original, 'echo checked'), 'checked', 'only the authorized plan executes');
    assert.equal(await run('echo agent-two'), 'agent-two');
    await session.waitUntilReady(signal);
    const transcript = session.transcript().data;
    assert.match(transcript, /\[Agent\]/u);
    assert.ok(transcript.includes(original));
    assert.doesNotMatch(transcript, /ELECTRON_RUN_AS_NODE|terminal-command\.js|mokrew-shell-|next\.json/u);
    if (!['bash', 'zsh'].includes(basename(path))) return;
    const recall = async (keys, suffix) => { session.write(keys); await expectLine(suffix) };
    await recall('\x1b[A', 'echo agent-two');
    await recall('\x1b[A', original);
    await recall('\x1b[A', 'echo human-first');
    await recall('\x1b[B', original);
    await recall('\x1b[B', 'echo agent-two');
    session.write('-edited\r');
    await session.waitUntilReady(signal);
    assert.match(await screen(), /\nagent-two-edited(\n|$)/u);
    // Bash runs PROMPT_COMMAND before Readline takes control of Ctrl-R.
    if (basename(path) === 'bash') await expectLine('test-shell>');
    session.write('\x12agent-one\r');
    await session.waitUntilReady(signal);
    assert.match(await screen(), /\nagent-one 中文(\n|$)/u);
    const multi = "echo 'line one'\necho 'line two'";
    assert.match(await run(multi), /line one\r?\nline two/u);
    await session.waitUntilReady(signal);
    session.write('\x1b[A\r');
    await session.waitUntilReady(signal);
    assert.equal((await screen()).match(/\nline one\nline two(?=\n|$)/gu)?.length, 2,
      'a multiline job is recalled as a single entry');
    const history = await screen();
    assert.doesNotMatch(history, /ELECTRON_RUN_AS_NODE|terminal-command\.js|mokrew-shell-/u);
    if (basename(path) === 'zsh') {
      session.write('unsetopt zle\r');
      await session.waitUntilReady(signal);
      assert.equal(await run('echo plain-input'), 'plain-input');
    }
    if (basename(path) === 'bash') {
      const exited = new Promise(resolve => session.exitWaiters.add(resolve));
      session.write('exit\r');
      await exited;
      const saved = fs.readFileSync(join(cwd, '.bash_history'), 'utf8');
      assert.ok(saved.includes('echo human-first\n' + original + '\necho agent-two\n'), saved);
      assert.doesNotMatch(saved, /ELECTRON_RUN_AS_NODE|terminal-command\.js|mokrew-shell-|\[Agent\]/u);
    }
  });
}

function fixture(t) {
  const dir = fs.realpathSync(fs.mkdtempSync(join(tmpdir(), 'mokrew-command-check-')));
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  fs.mkdirSync(join(dir, 'do c'));
  fs.writeFileSync(join(dir, 'do c', 'readme.txt'), '工作区\n');
  fs.writeFileSync(join(dir, 'notes 1.txt'), '  alpha  \n-x\n中文\n');
  fs.writeFileSync(join(dir, 'notes 2.txt'), 'beta\n');
  return dir;
}

function launchFor(path, command, env = environment) {
  if (path === cmd) return shellLaunch({ path, shell: 'cmd' }, undefined, command);
  return { path, args: [...flags(path), '-c', command], env };
}

function plan(cwd, path, source, permissionMode = 'read-only', env = environment) {
  const context = { callId: 'check', signal: new AbortController().signal, session: { permissionMode } };
  const forCommand = command => launchFor(path, command, env);
  const prepared = { shell: { path, shell: path === cmd ? 'cmd' : 'posix' }, launch: forCommand(source), forCommand };
  return checkTerminalCommand(fs, {}, probe, context, prepared, source, cwd, cwd, {});
}

function execute(cwd, { path, args, env, windowsVerbatimArguments }) {
  const result = spawnSync(path, args, { cwd, env, encoding: 'utf8', timeout: posix ? 5000 : 15000,
    windowsVerbatimArguments, argv0: windowsVerbatimArguments ? '"' + path + '"' : undefined });
  assert.ifError(result.error);
  assert.equal(result.signal, null);
  return { code: result.status, stdout: result.stdout, stderr: result.stderr };
}

async function compare(cwd, path, source, env = environment) {
  const { readOnly, approvals, launch } = await plan(cwd, path, source, 'read-only', env);
  assert.equal(readOnly, true, source);
  assert.equal(approvals, undefined);
  if (path === cmd && source.startsWith('git ')) {
    const trusted = windowsGitRoots().map(root => join(root, 'cmd', 'git.exe')).find(candidate => fs.existsSync(candidate));
    assert.equal(launch.path, trusted, source);
  } else assert.equal(launch.path, path);
  const expected = execute(cwd, launchFor(path, source, env));
  const actual = execute(cwd, launch);
  assert.deepEqual(actual, expected, path + ' ' + source + '\n' + JSON.stringify({ actual, expected }));
  return actual;
}

for (const shell of shells) {
  test(basename(shell) + ' preserves checked output, errors and exit status', async t => {
    const dir = fixture(t);
    const checks = [
      "printf '%s\\n' ./[[:alpha:]]*",
      "printf '%s\\n' ./do\\ [[:lower:]]/readme.txt",
      "printf '%s\\n' ./[a-z]*[[:digit:]].txt ./[!0-9]*",
      "printf '%s\\n' 'literal *' './[[:alpha:]]*' ./notes\\ ?.txt",
      "printf '%s\\n' ./*.missing",
      "printf '%s\\n' 'a'\\''b' '中文' ''",
      "printf '中文\\n' | wc -m",
      "LC_ALL=C printf 'abc\\n' | wc -c",
      'file="notes 1.txt"; head -n 1 "$file"',
      'dir="do c"; file="$dir/readme.txt"; cat < "$file"',
      "pattern='-x'; grep -ne \"$pattern\" 'notes 1.txt'",
      "for f in 'notes 2.txt' 'notes 1.txt'; do head -n 1 \"$f\"; done",
      'for f in ./*.txt; do if [ -f "$f" ]; then wc -l "$f"; fi; done',
      "for item in 'two words' 'a$b' '' '*'; do printf '<%s>\\n' \"$item\"; done",
      "for f in ./*.txt; do sort -- \"$f\"; done",
      "printf -- '-%s\\n' 'value'",
      "while IFS= read -r line; do printf '<%s>\\n' \"$line\"; done < 'notes 1.txt'",
      "printf ' a \\nb\\n' | while read -r text; do echo \"$text\"; done",
      "cat <<'NOTE'\n中文\n$HOME $(date)\nMOKREW_INPUT\nNOTE",
      "cat <<'NOTE' | wc -l\n第一行\n第二行\nNOTE\nprintf done",
      "cat <<-NOTE\n\tfirst\n\tsecond\n\tNOTE",
      "cat <<'NOTE'\nNOTE",
      "cat <<END && printf ok\nhello\nEND",
      "cat <<'FIRST' <<'LAST'\nfirst\nFIRST\nlast\nLAST",
      "printf '输入\\n' | while IFS='' read -r value; do printf '%s' \"$value\"; done",
      'if false; then echo no; elif true; then echo yes; else echo no; fi',
      'false && echo no',
      '(cd "do c" && pwd) && pwd',
      'printf "%s\\n" ok 2>&1 | cat',
    ];
    if (['bash', 'zsh'].includes(basename(shell))) checks.push(
      'file="notes 1.txt"; if [[ -f "$file" && -s "$file" ]]; then cat "$file"; fi',
      '[[ ( ! -d missing ) && abc == a* ]] && echo yes',
      '[[ 3 -ge 2 && "x" != "y" ]] || echo no',
      'for file in ./*.txt; do [[ -f "$file" ]] && head -1 "$file"; done',
      "cat <<< '短输入'",
    );
    for (const source of checks) await compare(dir, shell, source);
    const c = await compare(dir, shell, "printf '中文\\n' | wc -m", { ...environment, LC_ALL: 'C' });
    assert.equal(c.stdout.trim(), '7');
    const { launch } = await plan(dir, shell, 'pwd', 'read-only', { ...environment, BASH_ENV: 'fixture', MODEL_KEY: 'fixture' });
    assert.equal(launch.env.BASH_ENV, undefined);
    assert.equal(launch.env.MODEL_KEY, undefined);
    assert.equal(launch.env.LC_CTYPE, locale);
    assert.equal(launch.env.TZ, 'UTC');
    const bin = join(dir, "user's bin");
    fs.mkdirSync(bin);
    fs.symlinkSync(shell, join(bin, 'lookup-only'));
    const target = { ...environment, PATH: bin + ':' + environment.PATH };
    const lookup = await compare(dir, shell, 'command -v lookup-only && which lookup-only', target);
    assert.equal(lookup.stdout, (join(bin, 'lookup-only') + '\n').repeat(2));
    const scoped = await plan(dir, shell, 'command -v lookup-only && cat "notes 2.txt"', 'read-only', target);
    assert.ok(!scoped.launch.env.PATH.includes(bin));
    assert.match(scoped.launch.args.at(-1), /\/bin\/cat/u);
    t.diagnostic((checks.length + 2) + ' direct comparisons');
  });
}

const words = (...values) => values.map(value => ({ value, script: value, glob: false, mayBeOption: false }));

test('option arity is command-specific, including optional Git revisions and patterns beginning with a dash', () => {
  for (const verb of ['branch', 'tag']) {
    for (const flag of ['--merged', '--no-merged', '--contains', '--no-contains']) {
      for (const args of [[flag], [flag, 'HEAD'], [flag + '=HEAD'], [flag, '--list', 'v*']]) {
        assert.doesNotThrow(() => checkedGit(words(verb, ...args)));
      }
    }
    for (const args of [['--sort', '-committerdate'], ['--sort=-committerdate']]) {
      assert.doesNotThrow(() => checkedGit(words(verb, ...args)));
    }
    assert.throws(() => checkedGit(words(verb, '--sort')), /提供明确的参数值/u);
    assert.throws(() => checkedGit(words(verb, '--merged', '--unknown')), /未确认为只读/u);
    assert.throws(() => checkedGit(words(verb, '--sort', '-committerdate', 'new-ref')), { kind: 'write' });
    assert.throws(() => checkedGit(words(verb, '--', 'new-ref')), { kind: 'write' });
  }
  for (const args of [['-V'], ['--version'], ['--type-list'], ['--no-messages', '--files'], ['-ne', '-x'],
    ['--regexp=-x'], ['-e-x'], ['--regexp', '-x', '--', '-file'], ['--', '--unknown']]) {
    assert.doesNotThrow(() => checkReadCommand('rg', words(...args)));
  }
  assert.doesNotThrow(() => checkedGit(words('grep', '-ne', '-x', '--', 'README.md')));
  assert.throws(() => checkReadCommand('rg', words('-ne')), /参数值/u);
  assert.throws(() => checkReadCommand('rg', words('--version=1')), /未确认为只读/u);
  assert.throws(() => checkReadCommand('rg', words('-e', '-x', '--unknown')), { kind: 'unsupported' });
  for (const arg of ['-o', '-ro', '-oout', '--output=out']) {
    assert.throws(() => checkReadCommand('sort', words(arg)), { kind: 'write' });
  }
  assert.doesNotThrow(() => checkReadCommand('sort', words('--', '-o')));
});

test('real Git list queries preserve refs, output and the selected Git version', async t => {
  const dir = fixture(t);
  const git = (...args) => execFileSync('git', args, { cwd: dir, stdio: 'pipe', encoding: 'utf8' });
  git('init', '-q', '-b', 'query-fixture');
  git('add', 'notes 1.txt');
  git('-c', 'core.hooksPath=' + (posix ? '/dev/null' : 'NUL'), '-c', 'user.name=Fixture', '-c', 'user.email=fixture@example.invalid',
    '-c', 'commit.gpgsign=false', 'commit', '-qm', 'test query');
  const refs = git('show-ref');
  const index = fs.readFileSync(join(dir, '.git', 'index'));
  for (const query of ['--version', 'branch --merged', 'branch --no-merged HEAD', 'branch --contains',
    'branch --sort -committerdate', 'branch --sort=-committerdate', 'branch --list "query-*"',
    posix ? 'for-each-ref --sort -committerdate --format="%(refname:short)" refs/heads' : 'for-each-ref --sort -committerdate refs/heads',
    'tag --merged', 'grep -ne "-x" -- "notes 1.txt"']) {
    const result = await compare(dir, defaultShell, 'git ' + query);
    assert.equal(result.code, 0, query);
  }
  if (shells.includes('/bin/zsh')) {
    const glob = await compare(dir, '/bin/zsh', 'git branch --list query-*');
    assert.notEqual(glob.code, 0);
    assert.match(glob.stderr, /no matches found/u);
  }
  assert.equal(git('show-ref'), refs);
  assert.deepEqual(fs.readFileSync(join(dir, '.git', 'index')), index);
});

test('ripgrep queries agree with the original arguments and exit status', async t => {
  if (spawnSync('rg', ['--version']).status !== 0) return t.skip('no local ripgrep');
  const dir = fixture(t);
  for (const [query, args, status] of [
    ['--version', ['--version'], 0],
    ['--type-list', ['--type-list'], 0],
    ['--no-messages missing ./', ['--no-messages', 'missing', './'], 1],
    ['-ne "-x" "notes 1.txt"', ['-ne', '-x', 'notes 1.txt'], 0],
    ['--regexp=-x "notes 1.txt"', ['--regexp=-x', 'notes 1.txt'], 0],
    ['--regexp "-x" "notes 1.txt"', ['--regexp', '-x', 'notes 1.txt'], 0],
  ]) {
    const source = 'rg ' + query;
    if (posix) {
      assert.equal((await compare(dir, defaultShell, source)).code, status);
      continue;
    }
    // A PATH installation of rg is not a trusted System32 utility. Only execute the approved launch.
    const parsed = parseCmd(source);
    assert.equal(parsed.singleCommand, true);
    assert.deepEqual(parsed.calls[0].words, ['rg', ...args]);
    checkReadCommand('rg', words(...args));
    await assert.rejects(plan(dir, cmd, source), /程序 rg 未确认为只读/u);
    const request = await plan(dir, cmd, source, 'approval');
    assert.equal(request.readOnly, false);
    assert.equal(request.approvals[0].diagnostic.kind, 'unsupported');
    assert.equal(request.approvals[0].label, [cmd, dir, source].join('\n'));
    assert.deepEqual(request.launch.args, launchFor(cmd, source).args);
    const actual = execute(dir, request.launch);
    assert.deepEqual(actual, execute(dir, { path: 'rg', args, env: request.launch.env }), source);
    assert.equal(actual.code, status, source);
  }
});

test('read-only and approval modes explain the same failure without altering the original command', async t => {
  const dir = fixture(t);
  const prefix = 'echo "中文示例第一行 🌏"' + (posix ? '\n' : '\r\n');
  const checks = posix ? [
    ['"$cmd"\npwd\npwd', 'risk', /动态指定/u],
    ['echo "unclosed', 'syntax', /解析/u],
    ['cat <<BAD\n$HOME\nBAD', 'dynamic', /Here-document/u],
    ['cat <<END\nunfinished\n', 'syntax', /结束标记/u],
    ['printf "%s" "$(printf unresolved)"', 'dynamic', /命令替换/u],
    ['cat "./$file"', 'dynamic', /变量/u],
    ['sort -ro out.txt "notes 1.txt"', 'write', /-o/u],
    ['echo x > out.txt', 'write', /写入/u],
    ['git diff --output=out.txt', 'write', /--output/u],
    ['git add out.txt', 'write', /修改仓库/u],
    ['cp "notes 1.txt" out.txt', 'write', /修改文件/u],
    ['rg --not-a-real-option', 'unsupported', /选项/u],
    ["printf '%s\\n' ./[[:missing:]]*", 'unsupported', /字符集/u],
    ['while true; do echo hi; done', 'unsupported', /while/u],
    ['for file in a b; do cd "$file"; done', 'dynamic', /变量/u],
    ['for file in a b; do sort -o out.txt "$file"; done', 'write', /写入文件/u],
    ['for item in a b; do printf "$item"; done', 'dynamic', /%s/u],
    ['for item in a b; do test "$item" -eq 1; done', 'dynamic', /条件判断/u],
    ['for item in a b; do "$item"; done', 'risk', /动态指定/u],
    ['if true; then f=next; fi', 'dynamic', /赋值/u],
    ['name="a b"; cat $name', 'dynamic', /双引号/u],
    ['echo {a,"b"}', 'dynamic', /花括号/u],
  ] : [
    ['echo %CD%', 'dynamic', /变量展开/u],
    ['git for-each-ref --format="%(refname:short)" refs/heads', 'dynamic', /变量展开/u],
    ['type "unclosed', 'syntax', /引号未闭合/u],
    ['dir |', 'syntax', /连接符/u],
    ['dir &&', 'syntax', /连接符/u],
    ['type "notes 1.txt" >', 'syntax', /重定向缺少目标/u],
    ['type "notes 1.txt" >> out.txt', 'write', /重定向到 out\.txt/u],
    ['echo x > out.txt', 'write', /重定向到 out\.txt/u],
    ['git diff --output=out.txt', 'write', /--output/u],
    ['git add out.txt', 'write', /修改仓库/u],
    ['copy "notes 1.txt" out.txt', 'write', /修改文件/u],
    ['if exist "notes 1.txt" type "notes 1.txt"', 'unsupported', /控制语句/u],
    ['(dir && ver)', 'unsupported', /命令块/u],
    ['echo ^& literal', 'unsupported', /转义或续行/u],
    ['findstr alpha < "notes 1.txt"', 'unsupported', /输入重定向/u],
    ['del /f "notes 1.txt"', 'risk', /递归或强制删除/u],
  ];
  for (const [tail, kind, reason] of checks) {
    const source = prefix + tail;
    const request = await plan(dir, defaultShell, source, 'approval');
    const target = request.approvals?.[0];
    assert.equal(request.readOnly, false, source);
    assert.deepEqual(request.launch.args, launchFor(defaultShell, source).args);
    assert.equal(target.label, (posix ? '' : cmd + '\n') + dir + '\n' + source);
    assert.equal(target.diagnostic.kind, kind, source);
    assert.equal(target.diagnostic.line, 2, source);
    assert.match(target.diagnostic.message, reason, source);
    assert.match(approvalTargetLabel(target), /^第 2 行/u);
    await assert.rejects(plan(dir, defaultShell, source), error => {
      assert.ok(error.message.includes('第 2 行 ' + target.diagnostic.message), error.message);
      return true;
    });
  }
  assert.equal(fs.existsSync(join(dir, 'out.txt')), false);
  if (!posix) return;
  const source = 'echo "hello"';
  const continuation = prefix + 'sort -n \\\n  -o out.txt "notes 1.txt"';
  await assert.rejects(plan(dir, '/bin/sh', continuation), /第 3 行.*-o/u);
  if (shells.includes('/bin/zsh')) await assert.rejects(plan(dir, '/bin/zsh', 'echo =ls'), /等号路径展开/u);
  const unsupported = await plan(dir, '/bin/fish', source, 'approval');
  assert.equal(unsupported.readOnly, false);
  assert.match(unsupported.approvals[0].diagnostic.message, /Shell/u);
  assert.equal(unsupported.launch.path, '/bin/fish');
  assert.equal(fs.existsSync(join(dir, 'out.txt')), false);
});

test('CMD and PowerShell plans retain line numbers, redirections, and checked Git argument semantics', () => {
  const build = source => ({ path: 'test-shell', args: [source], env: {} });
  for (const newline of ['\r\n', '\n', '\r']) {
    const prefix = 'echo 中文' + newline;
    for (const [tail, kind] of [['echo %CD%', 'dynamic'], ['dir &&', 'syntax'], ['dir |', 'syntax'],
      ['type "broken', 'syntax'], ['echo >', 'syntax'], ['dir > output.txt', 'write'], ['git diff --output=out', 'write']]) {
      const source = prefix + tail;
      assert.throws(() => checkNativeShell(fs, probe, 'cmd', parseCmd(source), source, '', build, {}), { kind, line: 2 });
    }
  }
  const source = 'echo 中文\r\ngit branch --merged';
  const syntax = parseCmd(source);
  assert.equal(syntax.checkedStructure, true);
  assert.equal(syntax.calls[1].line, 2);
  const files = { statSync: () => ({ isFile: () => true }) };
  for (const kind of ['cmd', 'powershell']) {
    const result = checkNativeShell(files, probe, kind, syntax, source, '', build, environment);
    assert.match(result.args[0], /branch.*--merged/u);
    const output = { ...syntax, checkedStructure: false, writes: [{ path: 'report.txt', line: 2 }] };
    assert.throws(() => checkNativeShell(files, probe, kind, output, source, '', build, environment), { kind: 'write', line: 2 });
  }
});

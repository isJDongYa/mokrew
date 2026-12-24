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
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import { ShellIssue } from './shell-diagnostic.js';

export interface ShellArgument {
  value: string;
  script: string;
  glob: boolean;
  mayBeOption: boolean;
  line?: number;
}

interface Options {
  flags?: string;
  values?: string;
  /** Long options accepting no value, =value or a separate non-option value. */
  optionalValues?: string;
  /** Required arguments that can start with a dash, e.g. a regexp or a descending sort key. */
  literalValues?: string;
  pairs?: string;
  attached?: RegExp;
  leadingGlob?: boolean;
  writeOptions?: string;
}

const writingPrograms = new Set([
  'cp', 'mv', 'rm', 'rmdir', 'mkdir', 'touch', 'tee', 'truncate', 'ln', 'chmod', 'chown', 'chgrp',
  'copy', 'move', 'del', 'erase', 'rd', 'md', 'ren', 'rename', 'set-content', 'add-content', 'out-file',
  'new-item', 'remove-item', 'set-item', 'clear-content', 'copy-item', 'move-item', 'rename-item',
]);
export function uncheckedProgram(name: string, line?: number): ShellIssue {
  return writingPrograms.has(name.toLowerCase())
    ? new ShellIssue('write', '命令 ' + name + ' 可能修改文件，需要授权', line)
    : new ShellIssue('unsupported', '程序 ' + name + ' 未确认为只读', line);
}

const writingGitCommands = new Set([
  'add', 'apply', 'am', 'checkout', 'cherry-pick', 'clean', 'clone', 'commit', 'fetch', 'init', 'merge',
  'mv', 'pull', 'push', 'rebase', 'reset', 'restore', 'revert', 'rm', 'switch', 'update-ref',
]);

function options(args: ShellArgument[], rule: Options) {
  const flags = new Set(rule.flags?.split(' '));
  const values = new Set(rule.values?.split(' '));
  const optionalValues = new Set(rule.optionalValues?.split(' '));
  const literalValues = new Set(rule.literalValues?.split(' '));
  const pairs = new Set(rule.pairs?.split(' '));
  const writes = new Set(rule.writeOptions?.split(' '));
  const used = new Set<string>();
  const operands: ShellArgument[] = [];
  let end = false;
  for (let index = 0; index < args.length; index += 1) {
    const arg = itemAt(args, index);
    const text = arg.value;
    const unknown = (key: string) => writes.has(key)
      ? new ShellIssue('write', '选项 ' + key + ' 会写入文件', arg.line)
      : new ShellIssue('unsupported', '选项 ' + key + ' 未确认为只读', arg.line);
    if (!end && text === '--' && !arg.glob) {
      end = true;
      continue;
    }
    if (end || text === '-' || !text.startsWith('-')) {
      if (!end && arg.mayBeOption && !rule.leadingGlob) throw new Error('请在通配路径前使用 -- 或 ./');
      operands.push(arg);
      continue;
    }
    if (arg.glob) throw new Error('选项包含未加引号的通配符 ' + text);
    if (rule.attached?.test(text)) {
      used.add(text);
      continue;
    }
    const consume = (key: string, attached?: string) => {
      used.add(key);
      if (attached !== undefined) return;
      const next = args[index + 1];
      if (optionalValues.has(key) && (!next || next.value.startsWith('-'))) return;
      if (!next || next.glob || !literalValues.has(key) &&
          next.value.startsWith('-') && next.value !== '-' && !/^-\d+$/u.test(next.value)) {
        throw new ShellIssue('unsupported', '请为 ' + key + ' 提供明确的参数值', arg.line);
      }
      index += 1;
    };
    if (flags.has(text)) used.add(text);
    else if (values.has(text) || optionalValues.has(text)) consume(text);
    else if (pairs.has(text)) {
      const [name, value] = args.slice(index + 1, index + 3);
      if (!name || !value || name.glob || value.glob || !/^[A-Za-z_]\w*$/u.test(name.value)) {
        throw new Error('请为 ' + text + ' 提供明确的名称和值');
      }
      index += 2;
      used.add(text);
    }
    else if (text.startsWith('--')) {
      const equal = text.indexOf('=');
      const key = equal < 0 ? text : text.slice(0, equal);
      if (equal < 0 || !values.has(key) && !optionalValues.has(key)) throw unknown(key);
      consume(key, text.slice(equal + 1));
    } else {
      for (let letter = 1; letter < text.length; letter += 1) {
        const key = '-' + text[letter];
        if (flags.has(key)) used.add(key);
        else if (values.has(key)) {
          consume(key, text.slice(letter + 1) || undefined);
          break;
        } else throw unknown(key);
      }
    }
  }
  return { used, operands, end };
}

const ordinary: Record<string, Options> = {
  ls: { flags: '-a -A -b -C -d -F -G -h -i -l -n -o -p -q -r -R -s -S -t -u -1 --all --almost-all --directory --human-readable --recursive --reverse --classify --color',
    values: '--sort --time --time-style --format --block-size', attached: /^--color=(?:auto|always|never)$/u, leadingGlob: true },
  cat: { flags: '-A -b -e -E -n -s -t -T -u -v --number --number-nonblank --squeeze-blank --show-all', leadingGlob: true },
  head: { flags: '-q -v --quiet --verbose', values: '-n -c --lines --bytes', attached: /^-\d+$/u, leadingGlob: true },
  tail: { flags: '-q -v -r --quiet --verbose -f -F --follow', values: '-n -c --lines --bytes', attached: /^[+-]\d+$/u, leadingGlob: true },
  wc: { flags: '-c -l -m -w -L --bytes --lines --chars --words --max-line-length', leadingGlob: true },
  grep: { flags: '-a -b -c -E -F -G -h -H -i -I -l -L -n -o -P -q -r -R -s -v -w -x -z -Z --count --color --fixed-strings --extended-regexp --ignore-case --invert-match --line-number --only-matching --quiet --recursive --with-filename --no-filename --word-regexp',
    values: '-A -B -C -D -d -e -f -m --after-context --before-context --context --exclude --exclude-dir --include --max-count --regexp --file --label --binary-files',
    literalValues: '-e --regexp', attached: /^--color=(?:auto|always|never)$/u, leadingGlob: true },
  rg: { flags: '-a -b -c -F -H -h -i -I -l -L -n -N -o -P -p -q -s -S -u -U -v -V -w -x -z -0 --column --count --count-matches --files --files-with-matches --files-without-match --fixed-strings --heading --hidden --ignore-case --invert-match --json --line-number --no-heading --no-ignore --no-ignore-vcs --no-line-number --only-matching --quiet --smart-case --stats --text --trim --with-filename --word-regexp --multiline --multiline-dotall --pcre2 --no-config ' +
      '--version --help --type-list --no-messages --no-filename --no-ignore-parent --no-ignore-global --no-ignore-dot --no-ignore-exclude --no-ignore-files --no-require-git --follow --no-follow --no-hidden --byte-offset --line-regexp --null --null-data --case-sensitive --crlf --no-unicode --passthru --vimgrep --max-columns-preview --sort-files --glob-case-insensitive',
    values: '-A -B -C -d -e -f -g -m -M -r -t -T -j -E --after-context --before-context --context --color --colors --encoding --glob --iglob --max-count --max-columns --max-depth --max-filesize --regexp --replace --sort --sortr --threads --type --type-not --type-add --type-clear',
    literalValues: '-e --regexp',
  },
  sort: { flags: '-b -d -f -g -h -i -M -n -r -s -u -V -z --ignore-leading-blanks --ignore-case --numeric-sort --reverse --stable --unique --check',
    values: '-k -t --key --field-separator --sort --parallel --buffer-size', attached: /^--check=(?:quiet|silent|diagnose)$/u,
    writeOptions: '-o --output' },
  uniq: { flags: '-c -d -D -i -u -z --count --repeated --ignore-case --unique', values: '-f -s -w --skip-fields --skip-chars --check-chars' },
  cut: { flags: '-n -s -z --complement --only-delimited', values: '-b -c -d -f --bytes --characters --delimiter --fields --output-delimiter', leadingGlob: true },
  tr: { flags: '-c -C -d -s -t --complement --delete --squeeze-repeats --truncate-set1' },
  stat: { flags: '-L -l -n -q -r -s -t --file-system --dereference --terse', values: '-c -f --format --printf', leadingGlob: true },
  readlink: { flags: '-e -f -m -n -q -s -v -z --canonicalize --canonicalize-existing --canonicalize-missing --no-newline', leadingGlob: true },
  realpath: { flags: '-e -m -q -s -z --canonicalize-existing --canonicalize-missing --no-symlinks', values: '--relative-to --relative-base', leadingGlob: true },
  diff: { flags: '-b -B -c -i -N -q -r -s -u -w -y --brief --ignore-all-space --ignore-blank-lines --ignore-case --recursive --unified',
    values: '-C -I -L -U --ignore-matching-lines --label', attached: /^--unified=\d+$/u },
  uname: { flags: '-a -m -n -o -p -r -s -v --all --machine --nodename --release --sysname' },
  whoami: {},
  which: { flags: '-a -s' },
  id: { flags: '-G -g -n -r -u --groups --group --name --real --user' },
  du: { flags: '-a -c -h -H -k -L -m -P -s -x --all --bytes --human-readable --one-file-system --summarize --total',
    values: '-d --max-depth --exclude --threshold --block-size', leadingGlob: true },
  df: { flags: '-a -h -H -i -k -l -m -P -T --all --human-readable --inodes --local --portability --print-type --total',
    values: '--block-size --type --exclude-type', attached: /^--output(?:=[\w,]+)?$/u, leadingGlob: true },
  file: { flags: '-b -i -I -L -h -N -n -r -s --brief --mime --mime-type --mime-encoding --no-buffer --no-pad',
    values: '-e -F --exclude --separator', leadingGlob: true },
  ps: { flags: '-A -a -d -e -f -H -j -l -x -w --forest --no-headers',
    values: '-o -p -u -U -g -G -t --format --pid --user --sort' },
  cmp: { flags: '-l -s --quiet --silent --verbose', values: '-i -n --ignore-initial --bytes', leadingGlob: true },
  shasum: { flags: '-b -t -c -s -w --binary --text --check --status --warn --quiet --strict',
    values: '-a --algorithm', leadingGlob: true },
  sha256sum: { flags: '-b -t -c -w -z --binary --text --check --status --warn --quiet --strict', leadingGlob: true },
  jq: { flags: '-r -R -c -C -M -e -n -s -S -a -j --raw-output --raw-input --compact-output --color-output --monochrome-output --exit-status --null-input --slurp --sort-keys --ascii-output --join-output --tab --stream --unbuffered --version',
    values: '--indent', pairs: '--arg --argjson --rawfile --slurpfile', leadingGlob: false },
};

const sedPattern = String.raw`/(?:[^/\\\r\n]|\\[^\r\n])*/`;
const sedAddress = '(?:\\d+|\\$|' + sedPattern + ')';
const sedCommand = '(?:' + sedAddress + '(?:[ \\t]*,[ \\t]*' + sedAddress + ')?[ \\t]*!?[ \\t]*)?' +
  '(?:[pdq=]|s' + sedPattern + String.raw`(?:[^/\\\r\n]|\\[^\r\n])*/[gp0-9]*` + ')';
const sedExpression = new RegExp('^' + sedCommand + '(?:[ \\t]*[;\\n][ \\t]*' + sedCommand + ')*$', 'u');

function sed(args: ShellArgument[]): void {
  const expressions: string[] = [];
  let scriptExpected = true;
  let end = false;
  for (let index = 0; index < args.length; index += 1) {
    const arg = itemAt(args, index);
    if (!end && !arg.glob) {
      if (arg.value === '--') { end = true; continue }
      if (/^-(?:n|E|r)+$/u.test(arg.value) || arg.value === '--quiet' || arg.value === '--silent') continue;
      if (arg.value === '-e' || arg.value === '--expression') {
        const expression = args[++index];
        if (!expression || expression.glob) throw new Error('sed 需要明确的编辑表达式');
        expressions.push(expression.value);
        scriptExpected = false;
        continue;
      }
      if (/^-(?:[nEr]*i|-in-place(?:=|$))/u.test(arg.value)) throw new ShellIssue('write', 'sed 选项 ' + arg.value + ' 会修改文件', arg.line);
      if (arg.value.startsWith('-') && arg.value !== '-') throw new Error('sed 选项 ' + arg.value + ' 未确认为只读');
    }
    if (!end && arg.mayBeOption) throw new Error('请在 sed 的通配路径前使用 -- 或 ./');
    if (scriptExpected) {
      if (arg.glob) throw new Error('sed 表达式需要加引号');
      expressions.push(arg.value);
      scriptExpected = false;
    }
  }
  if (!expressions.length || expressions.some(expression => !sedExpression.test(expression.trim()))) {
    throw new Error('sed 表达式未确认为只读');
  }
}

const findFlags = new Set('-H -L -P -depth -print -print0 -ls -prune -quit -empty -xdev -mount -true -false -and -or -not -a -o ! ( ) ,'.split(' '));
const findValues = new Set('-name -iname -path -ipath -regex -iregex -type -xtype -size -mindepth -maxdepth -mtime -mmin -atime -ctime -newer -user -group -perm -printf'.split(' '));
function find(args: ShellArgument[]): void {
  let expression = false;
  for (let index = 0; index < args.length; index += 1) {
    const arg = itemAt(args, index);
    if (arg.mayBeOption) throw new Error('请以 ./ 开头指定 find 的通配路径');
    const text = arg.value;
    if (!expression && !text.startsWith('-') && !['!', '(', ')'].includes(text)) continue;
    if (findFlags.has(text) && !arg.glob) {
      if (!['-H', '-L', '-P'].includes(text)) expression = true;
    } else if (findValues.has(text) && !arg.glob) {
      expression = true;
      if (!args[index + 1] || itemAt(args, ++index).glob) throw new Error('find 需要为 ' + text + ' 提供明确的参数值');
    } else throw new Error('find 用法 ' + text + ' 未确认为只读');
  }
}

function awk(args: ShellArgument[]): void {
  const { operands } = options(args, { values: '-F -v' });
  const program = operands[0];
  if (!program || program.glob) throw new Error('awk 需要明确的查询表达式');
  // The native restricted mode also enforces the boundary at execution.
  const expressions = program.value.replace(/"(?:[^"\\\n]|\\.)*"/gu, '""');
  const actions = expressions.slice(Math.max(0, expressions.indexOf('{')));
  if (/\b(?:system|getline|fflush)\b|[@|\\]/u.test(expressions) || />/u.test(actions)) {
    throw new Error('awk 表达式包含需要检查的外部访问或重定向');
  }
}

export function checkReadCommand(name: string, args: ShellArgument[]) {
  if (name === 'locale') {
    const { operands } = options(args, { flags: '-a -m -c -k --all-locales --charmaps --category-name --keyword-name' });
    if (operands.some(arg => arg.glob || !/^[A-Za-z][A-Za-z0-9_]*$/u.test(arg.value))) throw new Error('locale 需要明确的语言环境名称或关键字');
    return;
  }
  if (name === 'unzip') {
    const [mode, archive] = args;
    if (args.length !== 2 || mode?.value !== '-l' || !archive || archive.glob || archive.mayBeOption || archive.value.startsWith('-')) {
      throw new Error('unzip 只允许使用 -l 查看指定压缩包');
    }
    return;
  }
  if (name === 'pwd') { options(args, { flags: '-L -P' }); return }
  if (name === 'date') {
    const { operands } = options(args, { flags: '-u --utc -R --rfc-email', values: '-r --reference' });
    if (operands.length > 1 || operands.some(arg => arg.glob || !arg.value.startsWith('+'))) throw new Error('date 只允许查询时间或指定输出格式');
    return;
  }
  if (name === 'sed') { sed(args); return }
  if (name === 'find') { find(args); return }
  if (name === 'awk' || name === 'gawk') { awk(args); return }
  if (name === 'printf') {
    if (args[0]?.glob || args[0]?.value === '-v') throw new Error('printf 需要明确的输出格式');
    return;
  }
  const rule = Object.hasOwn(ordinary, name) ? ordinary[name] : undefined;
  if (!rule) throw uncheckedProgram(name);
  const { operands, end } = options(args, rule);
  if (name === 'ps' && operands.some(arg => arg.glob || !/^(?:aux?w*|[0-9]+)$/u.test(arg.value))) {
    throw new Error('ps 只允许已确认的进程查询参数');
  }
  if (name === 'uniq' && (operands.length > 1 || operands.some(arg => arg.glob))) {
    throw new ShellIssue('write', 'uniq 的第二个文件参数是输出文件');
  }
  return { end };
}

const formatValues = '--format --pretty --abbrev --date';
const patchFlags = '-p -s -u -U --patch --no-patch --stat --numstat --shortstat --name-only --name-status --compact-summary --summary --check --raw --no-renames --find-renames --full-index --binary --no-ext-diff --no-textconv --no-color --color -b -w --ignore-all-space --ignore-space-change --ignore-space-at-eol --ignore-blank-lines --exit-code --quiet --relative --no-relative --no-prefix --minimal --patience --histogram --word-diff --no-word-diff';
const patchValues = '--unified --stat-width --stat-count --stat-name-width --diff-filter --diff-algorithm --src-prefix --dst-prefix --word-diff-regex --output-indicator-new --output-indicator-old --output-indicator-context -G -S -O';
const logOptions: Options = {
  flags: patchFlags + ' -z --oneline --no-decorate --decorate --graph --all --branches --tags --remotes --first-parent --merges --no-merges --reverse --follow --no-notes --no-show-signature --no-abbrev-commit --abbrev-commit --left-right --cherry-pick --ancestry-path --topo-order --date-order --author-date-order --full-history --simplify-merges',
  values: patchValues + ' ' + formatValues + ' -n --max-count --skip --author --committer --grep --since --after --until --before',
  attached: /^(?:-\d+|-U\d+|-[MC](?:\d+%?)?|--(?:color|decorate|word-diff|branches|tags|remotes|abbrev|find-renames)=.+)$/u,
  writeOptions: '--output',
};
const listOptions: Options = {
  flags: '-a -r -v --list --all --remotes --verbose --no-color --color --ignore-case --show-current --no-column --omit-empty --abbrev',
  values: '--sort --format --points-at',
  literalValues: '--sort',
  optionalValues: '--contains --no-contains --merged --no-merged',
  attached: /^--(?:(?:color|column)=.+|abbrev=\d+)$/u,
};

function gitConfig(args: ShellArgument[]): void {
  const first = args[0]?.value;
  const fields = { flags: '--local --worktree --global --system --includes --no-includes --show-origin --show-scope --show-names -z --null --bool --int --bool-or-int --path',
    values: '-f --file --blob --type' };
  const explicit = first === 'list' || first === 'get';
  const query = explicit ? args.slice(1) : args;
  const forms = explicit ? '--all --regexp --fixed-value' : '-l --list --get --get-all --get-regexp --get-urlmatch';
  const { used, operands } = options(query, { flags: fields.flags + ' ' + forms,
    values: fields.values + (explicit ? ' --value --default --url' : '') });
  const list = first === 'list' || used.has('--list') || used.has('-l');
  const data = [...used].filter(flag => forms.split(' ').includes(flag));
  if (explicit ? operands.length !== (list ? 0 : 1)
    : data.length !== 1 || (list ? operands.length !== 0 : operands.length < 1 || operands.length > 2)) {
    throw new Error('git config 只自动执行明确的 list、get 或 --get 查询');
  }
}

export function checkedGit(args: ShellArgument[]): { global: ShellArgument[]; invocation: [ShellArgument, ...ShellArgument[]]; safeguards: string[]; worktree: boolean } {
  let offset = 0;
  const global: ShellArgument[] = [];
  while (offset < args.length) {
    const option = itemAt(args, offset);
    if (option.glob) break;
    if (option.value === '--no-pager' || option.value === '--no-optional-locks') { offset += 1; continue }
    if (option.value !== '-C') break;
    const path = args[offset + 1];
    if (!path || path.glob || path.value.startsWith('-')) throw new Error('git -C 需要明确的目录');
    global.push(option, path);
    offset += 2;
  }
  const command = args[offset];
  if (!command || command.glob) throw new Error('git 需要明确的查询子命令');
  const verb = command.value;
  const operands = args.slice(offset + 1);
  let safeguards: string[] = [];
  let worktree = false;
  switch (verb) {
    case '--version':
    case 'version':
      if (operands.length) throw new Error('git version 无需参数');
      break;
    case 'status':
      options(operands, { flags: '-s -b -z -u --short --branch --porcelain --show-stash --long --ignored --no-ahead-behind --ahead-behind --no-renames --untracked-files',
        attached: /^(?:-[sbz]*u(?:no|normal|all)|--untracked-files=(?:no|normal|all)|--porcelain=v?[12]|--ignored=(?:traditional|no|matching)|--ignore-submodules=all)$/u });
      safeguards = ['--ignore-submodules=all'];
      worktree = true;
      break;
    case 'diff':
    case 'diff-files':
    case 'diff-index':
    case 'diff-tree': {
      const { used } = options(operands, { flags: patchFlags + ' -z -r --cache --cached --staged --no-index --submodule',
        values: patchValues, attached: /^(?:-U\d+|-[MC](?:\d+%?)?|--(?:color|word-diff|find-renames|submodule)=.+|--ignore-submodules=all)$/u,
        writeOptions: '--output' });
      safeguards = ['--no-ext-diff', '--no-textconv', '--ignore-submodules=all'];
      worktree = verb !== 'diff-tree' && !used.has('--cached') && !used.has('--staged') && !used.has('--no-index');
      break;
    }
    case 'log':
    case 'show':
      options(operands, logOptions);
      safeguards = ['--no-ext-diff', '--no-textconv'];
      break;
    case 'grep':
      options(operands, {
        flags: '-a -i -w -v -h -H -E -G -P -F -n -l -L -z -o -c -q -p -W --cached --untracked --no-index --no-recurse-submodules --no-textconv --text --ignore-case --line-number --column --fixed-strings --heading --count --only-matching --quiet --all-match --and --or --not --full-name --name-only --exclude-standard --no-exclude-standard --no-color --color',
        values: '-A -B -C -e -f -m --after-context --before-context --context --max-count --max-depth --threads',
        literalValues: '-e',
        attached: /^--color=(?:auto|always|never)$/u,
      });
      safeguards = ['--no-textconv'];
      break;
    case 'blame':
      options(operands, { flags: '-b -c -e -f -l -n -s -t -w -p --porcelain --line-porcelain --incremental --show-name --show-number --show-email --root --no-textconv',
        values: '-L -S --date --encoding --contents --ignore-rev --ignore-revs-file', attached: /^-[MC]\d*$/u });
      safeguards = ['--no-textconv'];
      worktree = true;
      break;
    case 'rev-list':
      options(operands, { flags: logOptions.flags + ' --count --objects --no-object-names --parents --children',
        ...optionalField('values', logOptions.values), ...optionalField('attached', logOptions.attached), writeOptions: '--output' });
      break;
    case 'ls-tree':
      options(operands, { flags: '-r -t -d -l -z --long --full-name --full-tree --name-only --name-status --object-only',
        values: '--format --abbrev' });
      break;
    case 'cat-file':
      options(operands, { flags: '-t -s -e -p --batch --batch-check --batch-command --unordered --buffer',
        attached: /^--(?:batch|batch-check|batch-command)=.+$/u });
      break;
    case 'config':
      gitConfig(operands);
      break;
    case 'stash':
      if (operands[0]?.value !== 'list' || operands[0].glob) throw new Error('git stash 只自动执行 list 查询');
      options(operands.slice(1), logOptions);
      break;
    case 'branch':
    case 'tag': {
      const { used, operands: names } = options(operands, verb === 'tag'
        ? { ...listOptions, flags: '--list -l -n --ignore-case --no-column --omit-empty --no-color --color',
          attached: /^(?:-n\d+|--(?:color|column)=.+)$/u }
        : listOptions);
      if (names.length && !used.has('--list') && !(verb === 'tag' && used.has('-l'))) {
        throw new ShellIssue('write', 'git ' + verb + ' 带名称会创建引用。查询时请使用 --list', names[0]?.line);
      }
      break;
    }
    case 'for-each-ref':
      options(operands, { flags: '--ignore-case --omit-empty --no-color --color',
        ...optionalField('optionalValues', listOptions.optionalValues), literalValues: '--sort',
        values: '--count --sort --format --points-at --exclude', attached: /^--color=(?:auto|always|never)$/u });
      break;
    case 'ls-files': {
      const { used } = options(operands, { flags: '-c -d -i -k -m -o -s -t -u -v -z --cached --deleted --ignored --killed --modified --others --stage --unmerged --exclude-standard --full-name --error-unmatch --deduplicate',
        values: '-x -X --exclude --exclude-from --exclude-per-directory --format' });
      worktree = used.has('-m') || used.has('--modified');
      break;
    }
    case 'rev-parse':
      options(operands, { flags: '-q --quiet --verify --show-toplevel --show-prefix --show-cdup --git-dir --absolute-git-dir --git-common-dir --is-inside-git-dir --is-inside-work-tree --is-bare-repository --symbolic-full-name --abbrev-ref --symbolic --short --end-of-options',
        values: '--git-path', attached: /^--(?:short=\d+|abbrev-ref=(?:strict|loose))$/u });
      break;
    case 'symbolic-ref': {
      const result = options(operands, { flags: '-q -s --quiet --short --no-recurse --recurse' });
      if (result.operands.length !== 1 || result.operands[0]?.glob) throw new Error('git symbolic-ref 只允许读取单个引用');
      break;
    }
    case 'remote':
      if (operands.some(arg => arg.glob || !['-v', '--verbose'].includes(arg.value))) throw new Error('git remote 只允许列出已有远端');
      break;
    case 'worktree':
      if (operands[0]?.value !== 'list' || operands[0].glob) throw new Error('git worktree 只允许 list 查询');
      options(operands.slice(1), { flags: '-v -z --verbose --porcelain' });
      break;
    case 'show-ref':
      options(operands, { flags: '-d -q -s --head --heads --tags --dereference --quiet --verify --hash',
        attached: /^--(?:hash|abbrev)=\d+$/u });
      break;
    default:
      if (writingGitCommands.has(verb)) throw new ShellIssue('write', 'git ' + verb + ' 可能修改仓库，需要授权', command.line);
      throw new Error('git ' + verb + ' 未确认为只读');
  }
  return { global, invocation: [command, ...operands], safeguards, worktree };
}

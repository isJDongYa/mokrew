# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Run the private XLSX suite locally. Requires a prebuilt tree and the fixture root."""
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
import argparse, csv, hashlib, json, os, platform, re, subprocess, time

SCRIPTS = json.loads(Path(__file__).with_name('xlsx-corpus.json').read_text(encoding='utf-8'))
CASES = [(name, entry['input'], entry['minimum']) for name, entry in SCRIPTS.items()]

# Audits re-execute each applicable script, not just the first example per command.
COMPILE = set("""checklists core formula-priority source-transactions sheet-ops sort-and-filters protection
package-security formula-groups rule-identities camera chart-authoring chart-dashboard chart-format chart-sheet
compatibility-lexicals csv-import directional-cells form-controls linked-workbooks mini-charts names native-shapes
object-identities pivot-date-groups pivot-slicer-filter pivot-timeline review rtd sheet-analysis sheet-distribution
specialized-charts standard-parts what-if worksheet-attachments worksheet-images worksheet-transfer engine-contract
command-matrix""".split())
ENTRIES = COMPILE | {'ast-details', 'scalar-functions', 'metadata-formulas', 'future-functions', 'local-cube'}
AUDITS = {
    '回归': (None, None, None, None),
    '轨迹': (None, 'XLSX_TRACE', 'transactions.tsv', 'trace-xlsx-transactions'),
    '入口': (ENTRIES, 'XLSX_REPLAYS', '三入口对照.jsonl', 'audit-xlsx-entries'),
    '编译': (COMPILE, 'XLSX_AUDIT', '编译对照.jsonl', 'audit-xlsx-outputs'),
}

def sha(path):
    with path.open('rb') as source:
        h = hashlib.sha256()
        for block in iter(lambda: source.read(1024 * 1024), b''):
            h.update(block)
        return h.hexdigest()

def run():
    cli = argparse.ArgumentParser(description=__doc__)
    cli.add_argument('library', type=Path, help='Parent of __echoink_document_fixtures__')
    cli.add_argument('output', type=Path, help='A new directory outside the fixture tree')
    cli.add_argument('--jobs', type=int, choices=range(1, 5), default=3)
    cli.add_argument('--full', action='store_true', help='also record normal, three-entry and compiler runs')
    cli.add_argument('--suite', choices=['regular', 'history', 'standards', 'all'], default='regular',
                     help='History uses the revision samples. Standards requires the local ECMA and ISO schema directories.')
    options = cli.parse_args()
    selected = [case for case in CASES if options.suite == 'all' or
                SCRIPTS[case[0]].get('suite', 'regular') == options.suite]
    if not selected:
        cli.error('No scripts registered for '+options.suite)
    library, out = options.library.resolve(), options.output.resolve()
    repo = Path(__file__).resolve().parents[1]
    corpus = library / '__echoink_document_fixtures__' / 'xlsx'
    if not corpus.is_dir() or corpus in out.parents:
        cli.error('Missing fixture tree or unsafe output path')
    out.mkdir(parents=True, exist_ok=False)
    tree = Path(os.environ.get('MOKREW_DOCUMENT_TREE', repo/'dist/tree')).resolve()
    if len({v['script'] for v in SCRIPTS.values()}) != len(CASES):
        cli.error('Duplicate corpus entry')
    suites = {str(path.relative_to(repo)) for path in (repo/'scripts/xlsx-checks').glob('*.mjs')}
    missing = suites.difference(entry['script'] for entry in SCRIPTS.values())
    if missing:
        cli.error('Unregistered workbook tests: ' + ', '.join(sorted(missing)))
    for entry in SCRIPTS.values():
        path = (repo/entry['script']).resolve()
        if not path.is_relative_to(repo/'scripts') or not path.is_file() or entry['input'] not in ('fixtures', 'library', 'environment'):
            cli.error('Invalid corpus entry '+entry['script'])
    env = dict(os.environ, MOKREW_DOCUMENT_TREE=str(tree), MOKREW_TEST1_DIR=str(library), XLSX_FAILURES=str(out/'repro'))
    for key in ['NODE_OPTIONS', 'XLSX_TRACE', 'XLSX_AUDIT', 'XLSX_REPLAYS', 'XLSX_STRICT_TRACE']:
        env.pop(key, None)

    def inventory():
        return {f.name: sha(f) for f in sorted(corpus.iterdir()) if f.is_file()}

    fixtures = inventory()
    meta = {'node': subprocess.check_output(['node', '--version'], text=True).strip(),
            'platform': platform.platform(), 'suite': options.suite, 'cases': len(selected), 'samples': fixtures,
            'scripts': {name: sha(repo/SCRIPTS[name]['script']) for name, _, _ in selected},
            'tree': (tree/'tree-lock.sha256').read_text().strip(),
            'commit': subprocess.check_output(['git', 'rev-parse', 'HEAD'], cwd=repo, text=True).strip(),
            'build': sha(tree/'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')}
    (out/'run.json').write_text(json.dumps(meta, ensure_ascii=False, indent=2)+'\n', encoding='utf-8')

    def check(spec):
        name, kind, minimum = spec
        log = folder/(name+'.log')
        source = SCRIPTS[name]['script']
        tokens = ['node'] + (['--test-name-pattern=^XLSX'] if name=='checklists' else []) + [source]
        args = [] if kind == 'environment' else [str(corpus if kind == 'fixtures' else library)]
        artifacts = folder/'artifacts'/name
        if args:
            args.append(str(artifacts))
        settings = dict(environment, MOKREW_CHECKLIST_SAVED=str(artifacts))
        start = time.monotonic()
        with log.open('wb') as stream:
            code = subprocess.run(tokens+args, env=settings, cwd=repo,
                                  stdout=stream, stderr=subprocess.STDOUT, timeout=600).returncode
        seconds = round(time.monotonic()-start, 3)
        text = log.read_text(encoding='utf-8')
        match = re.search(r'ℹ pass (\d+)', text)
        passed = int(match[1]) if match else 0
        ok = code == 0 and passed >= minimum
        if minimum:
            ok = ok and all('ℹ '+field+' 0' in text for field in ('fail','cancelled','skipped','todo'))
        else:
            ok = ok and ('passed' in text or 'occurrences restored' in text)
        print(area, name, 'ok' if ok else 'FAILED', passed, flush=True)
        if options.full:
            return [source, log.name, code if code else int(not ok), passed or '', seconds, sha(log)]
        return [source, ' '.join(tokens) + {'library':' "$T"', 'fixtures':' "$Q"', 'environment':''}[kind], passed or '单独断言', '通过' if ok else '失败', log.name, sha(log)]

    for area in (AUDITS if options.full else ['轨迹']):
        selection, key, path, hook = AUDITS[area]
        folder = out/area if options.full else out
        if selection is not None and selection.difference(SCRIPTS):
            raise RuntimeError('Unknown case in '+area)
        cases = [c for c in selected if selection is None or c[0] in selection]
        if not cases:
            continue
        folder.mkdir(exist_ok=True)
        environment = env.copy()
        if hook:
            environment[key] = str(out/path)
            environment['NODE_OPTIONS'] = '--import='+(repo/'scripts'/(hook+'.mjs')).as_uri()
        if area == '轨迹':
            environment['XLSX_STRICT_TRACE'] = '1'
        with ThreadPoolExecutor(max_workers=options.jobs) as pool:
            rows = list(pool.map(check, cases))
        if options.full:
            filename = '结果.tsv'
            header = ['脚本','日志','退出码','测试通过数','秒','SHA-256']
            failed = [r[0] for r in rows if r[2] != 0]
            total = sum(r[3] or 0 for r in rows)
        else:
            filename = '回归索引.tsv'
            header = ['脚本','复验命令','Node 通过数','结果','证据','日志 SHA-256']
            failed = [r[0] for r in rows if r[3] != '通过']
            total = sum(r[2] for r in rows if isinstance(r[2], int))
        with (folder/filename).open('x', encoding='utf-8', newline='') as f:
            writer = csv.writer(f, delimiter='\t', lineterminator='\n')
            writer.writerow(header)
            writer.writerows(rows)
        if fixtures != inventory():
            raise RuntimeError('Fixture files changed during the run')
        if failed:
            raise RuntimeError(f'Check logs for {failed}')
        if path and not (out/path).stat().st_size:
            raise RuntimeError('Empty audit '+area)
        if area in ('入口', '编译'):
            subprocess.run(['node', str(repo/'scripts/xlsx-differential.mjs'), area, str(out/path)],
                           cwd=repo, env=env, check=True)
        print(area, 'completed', len(rows), 'scripts with', total, 'tests', flush=True)

if __name__ == '__main__':
    run()

"""Run the private XLSX suite locally. Requires a prebuilt tree and the fixture root."""
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
import argparse, csv, hashlib, json, os, platform, re, subprocess, time

CASES = [
    ('checklists', 'T', 409),
    ('agent-read', 'T', 10),
    ('core', 'T', 12),
    ('ast-boundaries', 'T', 1),
    ('ast-concurrency', 'T', 12),
    ('layer-dependencies', 'Q', 0),
    ('ast-details', 'Q', 8),
    ('formula-priority', 'Q', 6),
    ('source-transactions', 'T', 14),
    ('scalar-functions', 'Q', 39),
    ('source-ast', 'T', 5),
    ('metadata-formulas', 'Q', 5),
    ('spill-interop', 'Q', 2),
    ('range-rules', 'Q', 2),
    ('sheet-ops', 'Q', 3),
    ('sort-and-filters', 'Q', 2),
    ('protection', 'Q', 1),
    ('save-atomicity', 'T', 3),
    ('cut-range', 'Q', 2),
    ('moved-references', 'Q', 2),
    ('future-functions', 'Q', 1),
    ('compatibility', 'Q', 1),
    ('package-security', 'Q', 2),
    ('formula-groups', 'Q', 1),
    ('formula-workbench', 'Q', 2),
    ('history-cleanup', 'Q', 1),
    ('source-attributes', 'Q', 1),
    ('source-elements', 'Q', 2),
    ('rule-identities', 'Q', 8),
    ('compound-revisions', 'Q', 2),
    ('analysis-source', 'Q', 1),
    ('authored-extensions', 'Q', 1),
    ('camera', 'Q', 2),
    ('chart-authoring', 'Q', 9),
    ('chart-dashboard', 'Q', 1),
    ('chart-format', 'Q', 5),
    ('chart-sheet', 'Q', 2),
    ('compatibility-lexicals', 'Q', 1),
    ('csv-import', 'Q', 1),
    ('directional-cells', 'Q', 2),
    ('drawing-sources', 'Q', 22),
    ('embedded-objects', 'Q', 1),
    ('extension-elements', 'Q', 0),
    ('external-data', 'Q', 1),
    ('financial-errors', 'Q', 1),
    ('find-replace', 'Q', 1),
    ('form-controls', 'Q', 2),
    ('formula-steps', 'Q', 1),
    ('linked-workbooks', 'Q', 1),
    ('local-cube', 'Q', 2),
    ('mini-charts', 'Q', 4),
    ('names', 'Q', 1),
    ('native-shapes', 'Q', 3),
    ('object-identities', 'Q', 7),
    ('offline-formulas', 'Q', 1),
    ('package', 'Q', 2),
    ('paste-all', 'Q', 1),
    ('pivot-date-groups', 'Q', 1),
    ('pivot-formulas', 'Q', 3),
    ('pivot-linked', 'Q', 3),
    ('pivot-metadata', 'Q', 5),
    ('pivot-rendering', 'Q', 5),
    ('pivot-revision', 'Q', 2),
    ('pivot-slicer-filter', 'Q', 1),
    ('pivot-slicer-insertion', 'Q', 1),
    ('pivot-timeline', 'Q', 1),
    ('review', 'Q', 6),
    ('revision-history', 'Q', 6),
    ('rtd', 'Q', 1),
    ('schema', 'Q', 1),
    ('sheet-analysis', 'Q', 2),
    ('sheet-distribution', 'Q', 1),
    ('sheet-financial', 'Q', 1),
    ('smart-fill', 'Q', 1),
    ('solver', 'Q', 2),
    ('specialized-charts', 'Q', 9),
    ('spelling', 'Q', 2),
    ('standard-parts', 'Q', 1),
    ('what-if', 'Q', 1),
    ('worksheet-attachments', 'Q', 2),
    ('worksheet-images', 'Q', 7),
    ('worksheet-transfer', 'Q', 3),
    ('xml-maps', 'Q', 1),
    ('engine-contract', 'T', 10),
    ('command-matrix', 'T', 38),
    ('core-properties', 'Q', 31),
    ('recovery', 'T', 23),
]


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
    options = cli.parse_args()
    library, out = options.library.resolve(), options.output.resolve()
    repo = Path(__file__).resolve().parents[1]
    corpus = library / '__echoink_document_fixtures__' / 'xlsx'
    if not corpus.is_dir() or corpus in out.parents:
        cli.error('Missing fixture tree or unsafe output path')
    out.mkdir(parents=True, exist_ok=False)
    env = dict(os.environ, XLSX_FAILURES=str(out/'repro'))
    for key in ['NODE_OPTIONS', 'XLSX_TRACE', 'XLSX_AUDIT', 'XLSX_REPLAYS', 'XLSX_STRICT_TRACE']:
        env.pop(key, None)

    def inventory():
        return {f.name: sha(f) for f in sorted(corpus.glob('xlsx-*')) if f.is_file()}

    fixtures = inventory()
    meta = {'node': subprocess.check_output(['node', '--version'], text=True).strip(),
            'platform': platform.platform(), 'cases': len(CASES), 'samples': fixtures,
            'commit': subprocess.check_output(['git', 'rev-parse', 'HEAD'], cwd=repo, text=True).strip(),
            'build': sha(repo/'dist/tree/node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')}
    (out/'run.json').write_text(json.dumps(meta, ensure_ascii=False, indent=2)+'\n', encoding='utf-8')

    def check(spec):
        name, kind, minimum = spec
        log = folder/(name+'.log')
        source = 'scripts/check-xlsx-'+name+'.mjs' if name!='checklists' else 'scripts/check-document-checklists.mjs'
        tokens = ['node'] + (['--test-name-pattern=^XLSX'] if name=='checklists' else []) + [source]
        if name == 'extension-elements':
            tokens.append('dist/tree')
        start = time.monotonic()
        with log.open('wb') as stream:
            code = subprocess.run(tokens+[str(corpus if kind=='Q' else library)], env=environment, cwd=repo,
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
        return [source, ' '.join(tokens)+' "$'+kind+'"', passed or '单独断言', '通过' if ok else '失败', log.name, sha(log)]

    for area in (AUDITS if options.full else ['轨迹']):
        selection, key, path, hook = AUDITS[area]
        folder = out/area if options.full else out
        if options.full:
            folder.mkdir()
        cases = [c for c in CASES if selection is None or c[0] in selection]
        if selection is not None and len(cases) != len(selection):
            raise RuntimeError('Unknown case in '+area)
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
        print(area, 'completed', len(rows), 'scripts with', total, 'tests', flush=True)


if __name__ == '__main__':
    run()

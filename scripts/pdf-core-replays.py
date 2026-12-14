"""K230. Recompute the failure history against immutable pre-fix controls.

The pre-fix references are intentionally separate from the input traces of
failed runs. A missing historical trace never becomes an observed input.
"""
from collections import Counter, defaultdict
from pathlib import Path
import json
import re
import runpy
import sys

HERE = Path(__file__).resolve().parent
guard = runpy.run_path(str(HERE / 'check-pdf-core-evidence.py'))
read, sha, require, digest, inside = map(guard.get, ('read', 'sha', 'require', 'digest', 'inside'))
SNAPSHOT = '9609e479b122'
FAILURES = 'f88f2e1ea60e15003c563a3beeca538f67b265d7f89c132d37a609a42c3f3456'
SCOPE = '649c2b95cae195ef5358bf7fa901b237ff2536c068afe56d0af80d020af9d947'
CONDITIONS = '7318b39585b3c9b6f14805afc323e117442faf6b5c5d6333dae3d96755a03616'
MINIMUM = 'pdf-core-mokrew-k223-standard-20261215-ff27.pdf'
ORIGINALS = ['pdf-67-native-accessible-reading.pdf', 'pdf-84-tagged-and-ruled-table-conversion.pdf']
MEMORY = ['pdf-core-mokrew-k212-1000-pages-20261214-d4be.pdf', 'comparison-45-cal-poly-cerebellum-10-pdfvt1.pdf',
          'pdf-20-scanned-registration-and-ocr.pdf', 'pdf-69-native-large-raster-tiles.pdf',
          'pdf-60-native-cid-vertical-and-cff-fonts.pdf', 'pdf-50-canal-native-links-bookmarks-and-text.pdf']
REPORT = 'core-quality-report'
ALIAS = ('desktop', 'cid-fonts')
CORRECTED = ('desktop', 'cidFonts')


def ids(names):
    return {digest('__echoink_document_fixtures__/pdf/'+name) for name in names}


def key(row):
    return ('desktop' if row.get('runner') or row['argv'][0]=='zsh' else 'engine', row['case'])


def bound(root, ref):
    path = inside(root, root/ref['record'])
    require(sha(path)==ref['digest'], 'receipt changed '+ref['record'])
    record = read(path)
    require(record['code']==ref['code'] and record['build']==ref['build'] and record['argv']==ref['command'],
            'historical command changed')
    evidence = inside(HERE.parent, Path(record['evidence']))
    require(sha(evidence/'run.log')==ref['log']==record['artifacts']['run.log'], 'historical log changed')
    require(record.get('observedInputs',[])==ref['inputs'], 'historical input list changed')
    return record


def traced(record):
    if not record.get('observedInputs'):
        return {}
    path = guard['check'](Path(record['evidence']), 'inputs.json', record['artifacts']['inputs.json'])
    ledger = read(path)
    require(ledger['build']==record['build'] and not ledger['changed'], 'unstable historical input')
    require([e['id'] for e in ledger['inputs']]==record['observedInputs'], 'unbound historical input')
    return {entry['id']:entry['digest'] for entry in ledger['inputs']}


def coverage(required, observed):
    require(bool(required), 'missing controlled input')
    require(required.keys() <= observed.keys(), 'missing replay input')
    require(all(observed[k]==v for k,v in required.items()), 'replay input changed')


def outcome(branch, row, current, failure_time):
    require(key(row)==branch, 'wrong execution branch')
    require(row['build']==current, 'stale replay')
    require(row['code']==0 and row['finished']>failure_time, 'no successful later replay')


def check_source_set(root, prior, replay, latest):
    def sources(record):
        directory = Path(record['evidence'])
        verified = guard['check'](directory, 'denominators.json', record['artifacts']['denominators.json'])
        data = read(verified)
        require(data['build']==record['build'] and sha(directory/'quality.md')==data['report'], 'report drift')
        for name, ref in data['sources'].items():
            path = inside(root,root/ref['path'])
            original = read(path)
            require(sha(path)==ref['digest'] and original['build']==record['build'] and
                    original['case']==name and original['code']==ref['code'], 'unbound aggregate source')
            if record is replay:
                require(ref['code']==0 and path==latest[key(original)][1].resolve(), 'stale aggregate source')
        return data['sources']
    old, new = sources(prior), sources(replay)
    require(len(old)==12 and old.keys()==new.keys(), 'report source omitted')
    return new


def controls(root):
    history = read(guard['check'](root/SNAPSHOT, '历史失败快照.json', FAILURES))
    prior = read(guard['check'](root/SNAPSHOT, '命令范围快照.json', SCOPE))
    plan = read(root/guard['BRANCHES'])
    for k,entry in prior.items():
        require(set(entry['runs']) <= set(plan[k]['runs']), 'branch removed from '+k)
    return {e['failure']['record']:e for e in history}


def validate_scenario(record):
    mode, name = key(record)
    if mode!='desktop':
        return
    require(record['argv'][-1]==name, 'desktop command mismatch')
    # Bind the selected module as well as the shared Electron runner.
    scenarios = re.findall(r"^\s*"+re.escape(name)+r":\s*\['\./(check-pdf-[^']+\.mjs)'",
                           (HERE/'check-desktop.mjs').read_text(), re.M)
    if scenarios:
        stamp = Path(record['evidence'])/'scripts.sha256'
        recorded = {line[66:]:line[:64] for line in stamp.read_text().splitlines()}
        for file in scenarios:
            require(sha(HERE/file)==recorded['scripts/'+file], 'scenario changed '+name)


def latest_runs(root, grouped, current, cache):
    newest = {}
    failures = {}
    for sequence in grouped.values():
        for timestamp, path, row in sequence:
            branch = key(row)
            newest[branch] = (timestamp,path,row)
            if row['code']:
                failures[str(path.relative_to(root))] = row
    require(newest[ALIAS][2]['code']!=0 and newest[CORRECTED][0]>newest[ALIAS][0],
            'invalid historical command has no correction')
    # The never-defined desktop spelling has no runnable branch.
    del newest[ALIAS]
    newest.pop(('engine','core-replays'),None)  # verified by the outer release audit
    indexes = {}
    for branch,(_,path,row) in newest.items():
        try:
            physical = guard['audit_branch'](row,root,current,cache,True)
            validate_scenario(row)
            indexes[branch] = dict(path=str(path.relative_to(root)),digest=sha(path),inputs=sorted(physical))
        except (ValueError, KeyError, OSError) as exc:
            raise ValueError(str(branch)+' '+str(exc)) from exc
    return newest, failures, indexes

def snapshot(root, grouped, current, cache):
    frozen = controls(root)
    newest, failures, indexes = latest_runs(root, grouped, current, cache)
    require(frozen.keys() <= failures.keys(), 'historical failure missing')
    require(all(failures[k]['build']==current or k in frozen or
                failures[k].get('observedInputs') for k in failures), 'uncontrolled old failure')
    dim = read(root/guard['BRANCHES'])
    criteria = read(guard['check'](root,'原始逐项验收条件.json',CONDITIONS))
    require(set(dim)==set(criteria) and all(dim[k]['title']==criteria[k]['title'] for k in dim),
            'checklist renumbered or renamed')
    mapped = runpy.run_path(str(HERE/'pdf-core-failure-report.py'))['related']
    receipt = read(root/SNAPSHOT/'构建环境-8203e92b.json')
    old_inputs = guard['index_inputs'](root,receipt)
    # Check both ordinary full inputs and the two-page regression, on each side.
    minimum = ids(ORIGINALS+[MINIMUM])
    # A script-only changeset may have frozen another inventory for the same binary.
    recorded = read(Path(newest[('engine','core-standard')][2]['evidence'])/'inputs.json')
    candidates = [read(file) for file in (root/current[:12]).glob('构建环境*.json')]
    matched = next(c for c in candidates if c['inputs']==recorded['inputIndex'] and c['tree']==current)
    expected = guard['index_inputs'](root,matched)
    required = {i:expected[i] for i in minimum}
    for branch in [('desktop','pdfCoreStandard'),('engine','core-standard')]:
        coverage(required,traced(newest[branch][2]))
    native_dir = Path(newest[('engine','core-standard')][2]['evidence'])
    desktop_dir = Path(newest[('desktop','pdfCoreStandard')][2]['evidence'])
    comparisons = read(native_dir/'reopened.json')
    require({r['name'] for r in comparisons}==set(ORIGINALS+[MINIMUM]), 'missing original or minimized case')
    for check in comparisons:
        name = check['name']
        require(check['native']==check['desktop']==sha(native_dir/(name+'.saved.pdf'))==
                sha(desktop_dir/('checked-'+name)), 'desktop/native output mismatch')
    data = []
    for relative, record in sorted(failures.items()):
        historic = frozen.get(relative)
        failure = root/relative
        failed = key(record)
        update = CORRECTED if failed==ALIAS else failed
        timestamp, path, replay = newest[update]
        if historic:
            require(bound(root,historic['failure'])==record,'wrong original failure')
            control = (historic['correctedCommand'] or historic)['latest']
            baseline = bound(root,control)
            require(key(baseline)==update and baseline['build'].startswith(SNAPSHOT),'foreign control branch')
            numbers = historic['numbers']
            observed = historic['observed']
            prior = historic['failure']['finished']
        else:
            control = None
            guard['check'](Path(record['evidence']),'run.log',record['artifacts']['run.log'])
            numbers = [k for k,v in dim.items() if failed[1] in v['runs']] or mapped.get(failed[1],'').split()
            observed = record.get('failure') or 'exit '+str(record['code'])
            prior = record['finished']
        require(numbers and observed, 'unclassified failure '+relative)
        outcome(update,replay,current,prior)
        exact = traced(record)
        controlled = traced(baseline) if historic else {}
        sources = {}
        if exact:
            coverage(exact,traced(replay))
        if update==('engine',REPORT):
            require(historic,'missing report control')
            sources = check_source_set(root,baseline,replay,newest)
        else:
            if historic and update==('engine','core-memory'):
                # Old runner spawned a separate GC process; its six files are
                # specified here, not inferred from an empty parent ledger.
                controlled = {i:old_inputs[i] for i in ids(MEMORY)}
            if historic:
                require(all(old_inputs[k]==v for k,v in controlled.items()), 'unregistered control')
                coverage(controlled,traced(replay))
            else:
                require(exact,'no observed input for new failure '+relative)
        first = next((p for t,p,b in grouped[update[1]] if t>prior and key(b)==update and not b['code']),None)
        require(first is not None, 'no successful recovery')
        data.append(dict(failure=relative,digest=sha(failure),failedBuild=record['build'],exit=record['code'],
                         log=record['artifacts']['run.log'],branch=failed,corrected=update if update!=failed else None,
                         expected={k:criteria[k] for k in numbers},observed=observed,recordedAtFailure=exact,
                         reference=control['record'] if control else None,controlled=controlled,sources=sources,
                         firstSuccess=str(first.relative_to(root)),firstSuccessDigest=sha(first),
                         fixedBuild=current,replay=indexes[update],exitAfter=replay['code']))
    return dict(build=current,history=FAILURES,scope=SCOPE,criteria=CONDITIONS,minimum=required,failures=data,
                latest={':'.join(k):v for k,v in sorted(indexes.items())})


def self_test(current):
    rejected = []
    branch = ('engine','core-standard')
    receipt = dict(case=branch[1],argv=['node'],finished=2,code=0,build=current)
    def deny(fn, *args):
        try:
            fn(*args)
        except ValueError as exc:
            rejected.append(str(exc))
        else:
            raise ValueError('invalid replay was accepted')
    for changes in [dict(build='0'*64),dict(code=1),dict(finished=1),dict(runner='desktop'),dict(case='other')]:
        deny(outcome,branch,{**receipt,**changes},current,1)
    controls = {key:digest(key) for key in ids(ORIGINALS+[MINIMUM])}
    for key in controls:
        deny(coverage,controls,{k:v for k,v in controls.items() if k!=key})
    deny(coverage,{},controls)
    deny(coverage,controls,{**controls,next(iter(controls)):'0'*64})
    return rejected


def audit_saved(root,grouped,current,cache):
    _,_,row = grouped['core-replays'][-1]
    location = Path(row['evidence'])
    evidence = read(guard['check'](location,'replays.json',row['artifacts']['replays.json']))
    actual = snapshot(root,grouped,current,cache)
    require(evidence==json.loads(json.dumps(actual)), 'replay evidence outdated')
    require(read(location/'rejections.json')==self_test(current),'missing negative controls')


def main(root, out):
    current = (HERE.parent/'dist/tree/tree-lock.sha256').read_text().strip()
    report = snapshot(root,guard['scan'](root),current,{})
    rejected = self_test(current)
    out.mkdir(parents=True, exist_ok=True)
    for name, value in [('replays',report),('rejections',rejected)]:
        (out/(name+'.json')).write_text(json.dumps(value,ensure_ascii=False,indent=2)+'\n')
    counts = Counter('recorded' if r['recordedAtFailure'] else 'references' for r in report['failures'])
    print('Verified',len(report['latest']),'execution branches,',dict(counts),'rejected',len(rejected),'negative controls')


if __name__=='__main__':
    main(Path(sys.argv[1]),Path(sys.argv[2]))

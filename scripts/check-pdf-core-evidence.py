"""Audit the evidence for each claimed PDF core check, without launching the app.

python3 scripts/check-pdf-core-evidence.py REPORT_DIRECTORY RESULTS_JSON OUTPUT_DIRECTORY [--release]
In --release mode every required branch must have run on this worktree's current
build, with a recorded input ledger. Nonzero exits never grant acceptance.
Release fails if a required run failed, a test was skipped, or a checklist item
is still unresolved, even when no previously accepted item needs reopening.
"""
from collections import defaultdict
from pathlib import Path
import argparse
import hashlib
import json
import re
import sys

REPO=Path(__file__).resolve().parents[1]
ID=re.compile(r'[0-9a-f]{64}')
BRANCHES='逐项回归范围.json'

def read(path):
    return json.loads(path.read_text())

def sha(path):
    with path.open('rb') as f:
        return hashlib.file_digest(f,'sha256').hexdigest()

def require(condition,reason):
    if not condition:
        raise ValueError(reason)

def inside(root,path):
    p=path.resolve(strict=True)
    require(p.is_relative_to(root.resolve()),'outside registered directory')
    return p

def check(root,key,expected):
    require(isinstance(key,str) and Path(key).name==key,'invalid artifact name')
    path=inside(root,root/key)
    require(sha(path)==expected,'artifact modified '+key)
    return path

def digest(name):
    return hashlib.sha256(name.encode()).hexdigest()

def index_inputs(root,receipt):
    registered={'__echoink_document_fixtures__/pdf/'+k:v for k,v in
                read(check(root/'基线',receipt['inputs']+'.json',receipt['inputs']))['sha256'].items()}
    public={digest(k):v for k,v in registered.items()}
    corpus=read(check(root,'样本分层基线.json',receipt['corpus']))
    for sample in corpus['samples']:
        key=sample['id']
        require(key not in public or public[key]==sample['sha256'],'overlapping input conflict')
        public[key]=sample['sha256']
    return public

def guard_ledger(ledger,row,receipt,expected):
    require(ledger.get('verified') is True and not ledger.get('changed'),'input digest changed')
    require(ledger['build']==receipt['build']==row['build'],'ledger build mismatch')
    require(ledger['manifest']==receipt['corpus'] and ledger.get('inputIndex')==receipt['inputs'],'wrong input index')
    require(ledger['script']==row.get('runnerHash'),'test script mismatch')
    observed=[]
    for entry in ledger['inputs']:
        key=entry['id']
        require(key in expected and expected[key]==entry['digest'] and entry['actions'],'input mismatch '+key)
        observed.append(key)
    require(observed==row['observedInputs'],'unrecorded input')
    return set(observed)

def audit_branch(row,root,current,cache,strict=False):
    case=row['case']
    build=row['build']
    require(row['code']==0 and row.get('sameBuild',True),'test failed or build changed')
    require(ID.fullmatch(build) and row['argv'],'build or command missing')
    if strict:require(build==current,'rerun on current build')
    evidence=inside(REPO,Path(row['evidence']))
    require(evidence.name==case,'case directory mismatch')
    artifacts=row.get('artifacts',{})
    require('run.log' in artifacts,'missing execution log')
    for name,expected in artifacts.items():
        check(evidence,name,expected)
    if strict:
        log=(evidence/'run.log').read_text(errors='replace')
        require(not re.search(r'^ℹ (?:skipped|cancelled|todo) [1-9][0-9]*\b',log,re.M),'incomplete test run')
    if 'build.sha256' in artifacts:
        require((evidence/'build.sha256').read_text().strip()==build,'desktop build mismatch')
        require((evidence/'exit-status.txt').read_text().strip()==case+' 0','desktop did not complete')
    elif (evidence/'run.json').exists():
        actual=read(evidence/'run.json')
        require(all(actual.get(k)==row[k] for k in ['build','case','argv','code']),'runner result mismatch')
    else:
        raise ValueError('missing runner status')
    ids=set()
    if 'inputs.json' in artifacts:
        ledger=read(evidence/'inputs.json')
        key=build,ledger.get('inputIndex')
        if key not in cache:
            matches=[]
            for path in sorted((root/build[:12]).glob('构建环境*.json')):
                data=read(path)
                if data['build']==build and data.get('inputs')==key[1]:
                    matches.append(data)
            require(matches,'missing frozen build or sample inventory')
            receipt=matches[0]
            require(receipt['branch'].startswith('chenjiandong/') and receipt['tree']==build,'unbound build')
            require(Path(receipt['worktree']).resolve()==REPO,'foreign worktree')
            cache[key]=receipt,index_inputs(root,receipt)
        receipt,expected=cache[key]
        ids=guard_ledger(ledger,row,receipt,expected)
        if row.get('runner'):
            declared={line[66:]:line[:64] for line in (evidence/'scripts.sha256').read_text().splitlines()}
            require(ledger['script']==declared.get('scripts/check-desktop.mjs'),'desktop runner mismatch')
            if strict:
                entry=next((line for line in (REPO/'scripts/check-desktop.mjs').read_text().splitlines()
                            if line.strip().startswith(case+': [') and './check-pdf-' in line),None)
                if entry:
                    file=re.search(r'\./([-\w.]+\.mjs)',entry)
                    if file:
                        relative='scripts/'+file[1]
                        require(sha(REPO/relative)==declared.get(relative),'desktop scenario changed')
        else:
            require(ledger['script']==row.get('scriptHash'),'script hash mismatch')
        if strict:
            script='scripts/check-desktop.mjs' if row.get('runner') else 'scripts/check-pdf-'+case+'.mjs'
            require(sha(REPO/script)==ledger['script'],'runner changed')
        if not ids and case=='core-holdout':
            for record in read(evidence/'holdout.json')['measures']:
                candidates=[k for k,v in expected.items() if k.startswith(record['key']) and v==record['sha256']]
                require(len(candidates)==1,'unbound holdout')
                ids.add(candidates[0])
        if case=='core-manifest':
            identity=read(evidence/'identity.json')
            require(identity['build']==build and identity['corpus']==receipt['corpus'],'identity mismatch')
            require(identity['samples']>0 and identity['fixtures']>0,'no input baseline')
            ids.update(expected)
    elif strict:
        require(case in {'desktop-files','core-signed-policy','core-quality-report'},'no ledger')
    return ids

def scan(root):
    grouped=defaultdict(list)
    for path in root.glob('????????????/*.json'):
        if path.name.startswith('构建环境'):continue
        row=read(path)
        if 'case' not in row or 'code' not in row:continue
        require(path.parent.name==row['build'][:12],'incorrect evidence folder '+str(path))
        log=Path(row.get('evidence',''))/'run.log'
        timestamp=row.get('finished') or (log.stat().st_mtime if log.is_file() else path.stat().st_mtime)
        grouped[row['case']].append((timestamp,path,row))
    for group in grouped.values():
        group.sort(key=lambda r:(r[0],r[1]))
    return grouped

def branches(registered,claim):
    required=set(registered['runs'])
    listed=set(claim.get('runs',[]))
    require(listed and required and required<=listed,'missing required branch')
    return sorted(listed)

def release_status(errors,reopen,unresolved):
    require(not errors,'failed required branches')
    require(not reopen,'invalidated results')
    require(not unresolved,'unresolved checklist items')


def audit(root,registry,dest,strict):
    entries=read(registry)
    plan=read(root/BRANCHES)
    require(set(entries)==set(plan)=={f'{i:03d}' for i in range(1,231)},'the registry must cover exactly K001–K230')
    grouped=scan(root)
    cache={}
    build=(REPO/'dist/tree/tree-lock.sha256').read_text().strip()
    require(sha(REPO/'dist/tree/tree-lock.json')==build,'current tree lock mismatch')
    passed={key:value for key,value in entries.items() if value['status']=='通过'}
    routing=defaultdict(list)
    for k,v in entries.items():
        for alias in set(v.get('runs',[]))|set(plan[k]['runs']):
            routing[alias].append(k)
    checks={}
    invalid={}
    for alias in sorted(routing):
        if not grouped.get(alias):
            invalid[alias]='no matching case'
            continue
        _,path,row=grouped[alias][-1]
        record={'path':str(path.relative_to(root)),'sha256':sha(path),'build':row['build'],'inputs':[]}
        checks[alias]=record
        try:
            record['inputs']=sorted(audit_branch(row,root,build,cache,strict))
        except (ValueError,OSError,KeyError,TypeError) as exc:
            invalid[alias]=str(exc)[:170]
    if strict or '230' in passed:
        import runpy
        if '230' in passed and 'core-replays' not in entries['230']['runs']:
            invalid['core-replays']='missing failure replay audit'
        if 'core-replays' in routing and 'core-replays' not in invalid:
            try:
                replay=runpy.run_path(str(Path(__file__).with_name('pdf-core-replays.py')))
                replay['audit_saved'](root,grouped,build,cache)
            except (ValueError,KeyError,TypeError,OSError,StopIteration,IndexError) as exc:
                invalid['core-replays']='failure replay audit: '+str(exc)[:160]
    reopen={}
    verified={}
    for k,claim in passed.items():
        try:
            names=branches(plan[k],claim)
            if k=='230':require('core-replays' in names,'missing failure replay audit')
            if k in ('223','230'):
                require({'core-standard','pdfCoreStandard'}<=set(names),'missing desktop or engine regression')
            bad=[name for name in names if name in invalid]
            require(not bad,', '.join(bad))
            inputs=sorted(set(key for n in names for key in checks[n]['inputs']))
            if strict:require(inputs,'no observed physical input')
            verified[k]={'cases':names,'builds':sorted({checks[n]['build'] for n in names}),'inputs':inputs}
        except ValueError as exc:
            reopen[k]=str(exc)
    dest.mkdir(exist_ok=True,parents=True)
    result={'build':build,'release':strict,'plan':sha(root/BRANCHES),'claims':sha(registry),
            'claimed':len(passed),'verified':verified,'reopen':reopen,'cases':checks,'errors':invalid}
    result['unresolved']=sorted(set(plan)-set(verified))
    if strict:
        try:
            release_status(invalid,reopen,result['unresolved'])
        except ValueError as exc:
            result['releaseFailure']=str(exc)
    (dest/'audit.json').write_text(json.dumps(result,ensure_ascii=False,indent=2)+'\n')
    print('Checked',len(entries),'rows,',len(verified),'verified,',len(reopen),'to reopen')
    return result

def adversarial(root,dest):
    # Copy one real checked result into the isolated test directory. No
    # published PDF, witness, fixture or archived report is modified.
    import copy
    import shutil
    import tempfile
    build=(REPO/'dist/tree/tree-lock.sha256').read_text().strip()
    _,path,original=scan(root)['core-shaping'][-1]
    require(original['build']==build and original.get('observedInputs'),'run and register core-shaping first')
    trial=[]
    def rejects(reason,fn):
        try:fn()
        except (ValueError,KeyError,OSError) as error:
            require(reason in str(error),'unexpected failure '+str(error)[:120])
            trial.append(reason)
        else:raise ValueError('false acceptance '+reason)
    with tempfile.TemporaryDirectory(dir=dest) as temp:
        file=Path(temp)/'core-shaping'
        shutil.copytree(original['evidence'],file)
        base=dict(original,evidence=str(file))
        check_row=lambda changed:audit_branch(changed,root,build,{},True)
        ids=check_row(base)
        require(ids==set(original['observedInputs']),'missing source identity')
        log=file/'run.log'
        initial=log.read_bytes()
        log.write_bytes(initial+b'\n'+'ℹ skipped 1\n'.encode())
        changed=copy.deepcopy(base)
        changed['artifacts']['run.log']=sha(log)
        rejects('incomplete test run',lambda:check_row(changed))
        log.write_bytes(initial)
        rejects('failed required branches',lambda:release_status({'core-quality':'failed'},{},['223']))
        rejects('invalidated results',lambda:release_status({},{'098':'changed'},['098']))
        rejects('unresolved checklist items',lambda:release_status({},{},['223']))
        release_status({},{},[])
        sample=file/'arabic.pdf'
        data=sample.read_bytes()
        sample.write_bytes(data+b' ')
        rejects('artifact modified',lambda:check_row(base))
        sample.unlink()
        rejects('No such file',lambda:check_row(base))
        sample.write_bytes(data)
        rejects('build changed',lambda:check_row(dict(base,code=1)))
        rejects('rerun on current build',lambda:check_row(dict(base,build='0'*64)))
        rejects('runner result mismatch',lambda:check_row(dict(base,argv=['modified'])))
        entry=read(root/BRANCHES)['098']
        rejects('missing required branch',lambda:branches(entry,{'runs':entry['runs'][:-1]}))
        ledger=file/'inputs.json'
        old=ledger.read_bytes()
        for reason in ('input mismatch','wrong input index','input digest changed','ledger build mismatch'):
            candidate=copy.deepcopy(base)
            r=json.loads(old)
            if reason=='input mismatch':r['inputs'][0]['digest']='0'*64
            elif reason=='wrong input index':r['manifest']='0'*64
            elif reason=='input digest changed':r['verified']=False
            else:r['build']='0'*64
            ledger.write_text(json.dumps(r))
            candidate['artifacts']['inputs.json']=sha(ledger)
            rejects(reason,lambda:check_row(candidate))
        ledger.write_bytes(old)
        require(check_row(base)==ids,'restored witnesses rejected')
    result=dict(record=str(path.relative_to(root)),build=build,source=sha(path),rejected=trial,restored=True)
    (dest/'tamper.json').write_text(json.dumps(result,indent=2)+'\n')
    print('Verified restored artifacts and',len(trial),'rejected evidence defects')

def main():
    args=argparse.ArgumentParser(description=__doc__)
    args.add_argument('report',type=Path)
    args.add_argument('registry',type=Path)
    args.add_argument('output',type=Path)
    args.add_argument('--release',action='store_true')
    args.add_argument('--self-test',action='store_true')
    opts=args.parse_args()
    if opts.self_test:
        adversarial(opts.report,opts.output)
        return 0
    result=audit(opts.report,opts.registry,opts.output,opts.release)
    if result.get('releaseFailure'):
        print('Release blocked:',result['releaseFailure'],'| unresolved:',', '.join(result['unresolved']))
        return 1
    return 1 if result['reopen'] else 0

if __name__=='__main__':sys.exit(main())

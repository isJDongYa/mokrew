# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Seal once, then independently verify the K1/K2 worktree, sample and evidence indexes."""
import argparse
import csv
import hashlib
import json
import os
from pathlib import Path
import re
import runpy
import subprocess
import tempfile
import shutil
from xml.etree import ElementTree as ET
from zipfile import ZipFile

def require(ok, message):
    if not ok:
        raise ValueError(message)

def digest(file):
    return hashlib.sha256(file.read_bytes()).hexdigest()

def data(path):
    return json.loads(path.read_bytes())

def rows(path):
    with path.open(encoding='utf-8-sig', newline='') as stream:
        return list(csv.reader(stream, delimiter='\t'))[1:]

def git(*args):
    return subprocess.check_output(['git', *args]).decode().strip()

def checked_file(base, name, *, allow_empty=False):
    path = (base/name).resolve()
    require(base in path.parents and path.is_file() and (allow_empty or path.stat().st_size), 'missing evidence '+name)
    return path

def verify_runs(folder):
    suite = runpy.run_path(str(Path(__file__).with_name('run-xlsx-corpus.py')))
    results = {}
    for area, (selection, *_) in suite['AUDITS'].items():
        expected = {name: bound for name, _, bound in suite['CASES'] if selection is None or name in selection}
        runs = rows(folder/area/'结果.tsv')
        require(len(runs) == len(expected), area+' incomplete')
        total = 0
        for script, log, code, count, seconds, sha in runs:
            name = log.removesuffix('.log')
            source = suite['SCRIPTS'].get(name, {}).get('script')
            require(script == source and name in expected and log == name+'.log', 'unexpected '+script)
            require(code == '0' and int(count or 0) >= expected.pop(name) and float(seconds) > 0, 'incomplete '+script)
            require(digest(folder/area/log) == sha, area+' log mismatch '+log)
            total += int(count or 0)
        results[area] = [len(runs), total]
    require(results['回归'] == results['轨迹'], 'trace run lost tests')
    return results

def check_external(folder, history):
    capture = data(folder/'本轮对照.json')
    old = data(history/'本轮对照.json')
    for key in ('product', 'locale', 'input', 'native', 'matrix', 'exhaustiveNative', 'exhaustiveInput'):
        require(capture[key] == old[key], 'unverified External input '+key)
    api = runpy.run_path(str(Path(__file__).with_name('audit-xlsx-external.py')))
    field = api['field_bindings'](folder/'477函数/External-函数复算.xlsx')['C164']
    require(field['cache']=='#VALUE!' and field['errorType']==12 and field['decoded']=='#FIELD!', 'field binding')
    for group, corrections in [('rows', {'J37': 'PHONETIC'}), ('fullCatalog', {'477!C164': 'FIELDVALUE'})]:
        # Freeze independently observed External values. The two resolved comparisons must stay resolved.
        base = {r['address']:r for r in old[group]}
        for row in capture[group]:
            addr = row['address']
            prior = base.pop(addr)
            for key in ('name','expression','initial','variant','external','formulaState'):
                require(prior[key] == row[key], 'External '+addr+' '+key)
            if addr in corrections:
                expected = field['decoded'] if addr=='477!C164' else row['external']['value']
                require(row['name'] == corrections[addr] and row['comparison'] == '相符'
                        and row['mokrew'] == expected, 'lost fix '+addr)
            else:
                require(prior['comparison'] == row['comparison'], 'new comparison '+addr)
                a, b = prior['mokrew'], row['mokrew']
                ok = type(a) is type(b) and a == b
                if type(a) in (int, float) and type(b) in (int, float):
                    ok = abs(a-b) <= max(abs(a)*1e-12, 1e-13)
                require(ok, 'changed calculation '+addr)
        require(not base, 'missing External cells')
    witness = folder/'兼容'
    actual = api['evaluate'](witness, False)
    # A historical capture against different input cannot approve an ordinary save.
    baseline=os.environ.get('XLSX_K3_REVIEWED_BASELINE')
    approval=os.environ.get('XLSX_K3_REVIEW')
    require(baseline and approval, 'ordinary-save capture requires independent baseline and review')
    api['review'](actual,data(Path(baseline)),data(Path(approval)),api['provenance'](actual))
    semantics = api['semantic_results'](witness, actual)
    require(data(witness/'核心复现.json')['cache'] ==
            {'injected':477,'before':477,'sourceCounts':{'calculated':477},'differences':[]}, 'poisoned cache')
    return semantics['counts']

def verify_disclosure(design):
    folder = design/'XLSX差异清单'
    md = folder/'XLSX差异清单.md'
    book = folder/'XLSX差异清单.xlsx'
    ids = ['D%02d'%i for i in range(1,21)]+['X%02d'%i for i in range(1,16)]
    require(re.findall(r'^### ([DX]\d+)\s',md.read_text(),re.M)==ids, 'difference markdown')
    with ZipFile(book) as package:
        require(package.testzip() is None, 'unreadable workbook')
        strings = [''.join(n.text or '' for n in item.findall('.//{*}t'))
                   for item in ET.fromstring(package.read('xl/sharedStrings.xml'))]
        for n, ref in enumerate(['A5:J40','A5:O41','A5:U77','A5:K66'], 1):
            sheet = ET.fromstring(package.read(f'xl/worksheets/sheet{n}.xml'))
            table = ET.fromstring(package.read(f'xl/tables/table{n}.xml'))
            require(sheet.find('.//{*}pane').get('topLeftCell') == 'C6', 'missing frozen headers')
            require(table.get('ref') == ref and table.find('{*}autoFilter') is not None, 'table bounds')
            require(not sheet.findall('.//{*}f') and not sheet.findall('.//{*}c[@t="e"]'), 'live probe or error')
            if n == 1:
                cells = {c.get('r'):strings[int(c.findtext('{*}v'))] if c.get('t')=='s' else c.findtext('{*}v')
                         for c in sheet.findall('.//{*}c')}
                require([cells['A'+str(i)] for i in range(6,41)] == ids, 'difference workbook')
    files = [md, book]
    for root in [folder/'复现文件', folder/'复现文件/第二轮']:
        index = root/'SHA256.tsv'
        files.append(index)
        for name, sha, size in rows(index):
            path = checked_file(root, name)
            require(digest(path) == sha and path.stat().st_size == int(size), 'difference evidence '+name)
            files.append(path)
    return files

def checklist(folder, first, second):
    labels = {r[4] for r in rows(first/'回归索引.tsv')}
    replacements = {
        'WPS函数逐格.tsv':'首轮/WPS函数逐格.tsv','WPS实机往返.tsv':'首轮/WPS实机往返.tsv',
        'interop.log':'首轮/interop.log','函数复算.json':'首轮/函数复算.json','反向往返.json':'首轮/反向往返.json',
        '对象复算.log':'首轮/对象复算.log','对象往返.json':'首轮/对象往返.json',
        '命令实测.tsv':'命令路径与覆盖.tsv','函数实测.tsv':'函数覆盖.tsv','代码摘要.tsv':'新目录/输入文件.json',
        'tiers-core.log':'分层/tiers-core.log','tiers-layers.log':'分层/tiers-layers.log',
        'tiers-extended.log':'分层.log','性能汇总.tsv':'首轮核验.log','性能预算.log':'首轮核验.log',
        '全样本复跑.log':'轨迹/结果.tsv','全样本复跑/run.json':'本机样本读取.json',
        '样本索引.tsv':'本机样本读取.json','回归索引.tsv':'回归/结果.tsv','逐项验收.tsv':'回归/结果.tsv',
        '发布门禁拒绝.log':'缺项负控.log','验证缺项.py':'矩阵负控.log','复核索引.py':'新目录/输入文件.json',
        '复跑说明.md':'分层.log','图表与锚点.json':'图表各阶段.json'}
    result = [['编号','级别','事项','本机结论','原验收证据','当前证据','复验边界']]
    for base, count, key, pin in [
        (first,160,'XLSX-K-','13962a25cbc1ff33ebf7fb87673130c2c58fdbe1b8c01454df76e00e6403da4e'),
        (second,64,'XLSX-K2-','7ec3a5d27f4e2b8ae62327405eb6a5d1b6044544443f030768067873dd9b0475')]:
        source = base/'逐项验收.tsv'
        require(digest(source)==pin, 'unrecognized original checklist '+key)
        plan = next(base.parents[1].glob('XLSX_核心引擎*清单.md')).read_text()
        boxes = re.findall(r'^- \[x\] \*\*(XLSX-K2?-\d+) · (P\d) · (.*?)\*\*', plan, re.M)
        entries = rows(source)
        require(len(boxes) == len(entries) == count, 'checklist size')
        for i, row in enumerate(entries, 1):
            ident, priority = row[:2]
            title, status, links = (row[2],row[4],row[6]) if base==first else (row[3],row[2],row[5])
            require(ident == key+'%03d'%i and status == '通过' and boxes[i-1] == (ident,priority,title), ident)
            mapped = []
            for link in re.split('[、;]',links):
                checked_file(base,link)
                name = replacements.get(link,link)
                if base == first:
                    if link in labels:
                        name = '回归/'+link
                    elif re.fullmatch(r'S\w+-1\.json',link):
                        name = '性能/'+link
                checked_file(folder,name)
                mapped.append(name)
            if ident in ('XLSX-K2-013','XLSX-K2-045'):
                mapped.append('补充差异核验.log')
            if ident in ('XLSX-K-061','XLSX-K2-030'):
                mapped.extend(['矩阵负控.log','参数矩阵.json'])
            note = '封存 目标软件保存件对照，未重做外部应用操作' if 'External' in title+links or ident in (
                'XLSX-K-146','XLSX-K2-013','XLSX-K2-045') else '本机样本与原判据'
            if ident in ('XLSX-K-149','XLSX-K-150','XLSX-K2-063','XLSX-K2-064'):
                note = '验证核验流程与拒绝分支，正式批准另行核对'
            result.append([ident,priority,title,'通过',links,';'.join(dict.fromkeys(mapped)),note])
    return ''.join('\t'.join(row)+'\n' for row in result)

def archives(design, first, second):
    # The old receipt includes the public, evolving difference list. Its original
    # bytes now live under the dated archive and must still match the old receipt.
    k3 = design/'core list3/验收'
    manifest = k3/'2026-12-13-十一项修复/证据摘要.tsv'
    require(digest(manifest)=='19ee1bbedc3d8cf31d0aef42e0a5c104843f56331626209d7c3c520bdf8c73ab','K3 receipt')
    for name, size, sha in rows(manifest):
        base = k3/'2026-12-13-差异初版' if name.startswith('XLSX差异清单/') else design
        path = checked_file(base, name, allow_empty=int(size)==0)
        require(path.stat().st_size == int(size) and digest(path)==sha, name)
    frozen=k3/'2026-12-13-十一项修复/WPS证据.json'
    require(digest(frozen)=='4f948989ede8586a621868205e010f9af7571791912bedf08f008375a5ab46e2',
            'changed historical calculation capture')
    historical=k3/'2026-12-13-十一项修复/扩展错误.json'
    require(digest(historical)=='bbb59d8e9eccd2e14bb55e4e71e05a9e4461432e3c2546d2b3bfd291139974a8',
            'changed historical error bindings')
    semantics=data(historical)
    require(semantics['main'] == {'exact':54,'precision':17,'same-extended-error':1}, 'historical main drift')
    require(semantics['counts'] == {'exact':338,'precision':236,'same-extended-error':6,'type':31,'value':5},
            'historical expansion drift')
    require(digest(second/'证据摘要.tsv')=='90fda1a99b2012d38a3b859d60d683037ecdd753b26271c734865ca5286c6b07','K2 receipt')
    for name, sha in rows(second/'证据摘要.tsv'):
        require(digest(checked_file(second.parents[1],name,allow_empty=True))==sha, name)
    require(digest(first/'回归索引.tsv')=='503c82613257450c74840a8cb447c104e26d3064d75ed556a48c4e67b25e80a3','K1 index')
    for _, _, _, status, name, sha in rows(first/'回归索引.tsv'):
        require(status=='通过' and digest(checked_file(first,name))==sha, name)
    print('Historical K1 logs and K2 / K3 receipts verified')

def negative(folder):
    # Use real copies, not hard links into a sealed or user-owned folder.
    with tempfile.TemporaryDirectory(prefix='xlsx-negative-') as root:
        target = Path(root)/'evidence'
        shutil.copytree(folder, target, ignore=shutil.ignore_patterns('全样本复跑','清单生成'))
        args = ['node','scripts/validate-xlsx-round-two.mjs',str(target)]
        subprocess.run(args,check=True)
        cases = [
            ('回归版本.json',None), ('参数矩阵.json',b'[]'), ('命令路径与覆盖.tsv',b'wrong'),
            ('三入口对照.jsonl',None), ('编译对照.jsonl',b'{}\n'), ('External-Core2.xlsx',b'wrong'),
            ('回归/agent-read.log',b'no pass'), ('图表-重开-full.xlsx',b'corrupt'),
            ('专项轨迹.tsv',b'bad\tedit\tvisit\tforbidden\t1\t1\n'),
            ('新目录/样本.log',b'not run'), ('性能/S7grid-2.json',None),
        ]
        for name, change in cases:
            file = target/name
            before = file.read_bytes()
            if change is None:
                file.unlink()
            else:
                file.write_bytes(change)
            result = subprocess.run(args,capture_output=True)
            require(result.returncode!=0 and result.stderr, 'accepted damage '+name)
            file.write_bytes(before)
            print('rejected',name)
        subprocess.run(args,check=True)
        print(len(cases),'negative controls passed')

def run(folder, mode):
    design = folder.parents[2]
    first = design/'core list/验收/2026-12-13-核心全表'
    second = design/'core list2/验收/2026-12-13-第二轮'
    require(folder.parent == second.parent and folder != second, 'use a fresh core list2 acceptance folder')
    if mode == 'negative':
        negative(folder)
        return
    archives(design,first,second)
    if mode == 'archives':
        return
    if mode == 'seal':
        subprocess.run(['node','scripts/validate-xlsx-engine.mjs',str(folder)],check=True)
        subprocess.run(['node','scripts/validate-xlsx-round-two.mjs',str(folder)],check=True)
    require(digest(first/'样本索引.tsv') == '07be453e407b491e87577d3dc06f277283d8e68e3e6def509c0fb162b8d6d7fa','K1 sample index')
    expected = {r[0]:r[3] for r in rows(first/'样本索引.tsv') if r[0].startswith('xlsx-')}
    library = data(folder/'本机样本读取.json')
    require(len(library)==len(expected) and {r['name']:r['sha256'] for r in library}==expected, 'private samples changed')
    for path in ('构建.log','类型检查.log','矩阵负控.log','分层/tiers-regression.log','新目录.log','核验.log','首轮核验.log','缺项负控.log'):
        checked_file(folder,path)
    for name in ('矩阵负控.log','分层/tiers-regression.log'):
        log = (folder/name).read_text()
        require('ℹ pass 4\n' in log and 'ℹ fail 0\n' in log, 'regression controls missing')
    require('11 negative controls passed' in (folder/'缺项负控.log').read_text(), 'negative controls')
    source = data(folder/'新目录/输入文件.json')
    tracked = git('ls-files','-z','-c','-o','--exclude-standard').strip('\0').split('\0')
    current = {n:digest(Path(n)) for n in sorted(set(tracked)) if n and Path(n).is_file()}
    require(current==source, 'worktree differs from independent build')
    require((folder/'基准提交.txt').read_text().strip()==git('rev-parse','HEAD'), 'checkout changed during the run')
    packages = Path(os.environ.get('MOKREW_DOCUMENT_TREE', 'dist/tree'))/'node_modules/@mokrew'
    build = {}
    for name in ('contracts','document','growth.document.xlsx','growth.documents'):
        files = sorted((packages/name/'dist').rglob('*.js'))
        require(files, 'missing '+name)
        build.update({str(f):digest(f) for f in files})
    main = packages/'growth.document.xlsx/dist/engine/xlsxRuntime/session.js'
    require('session.js '+digest(main) in (folder/'新目录.log').read_text(), 'independent engine build differs')
    extra = verify_disclosure(design)
    results = verify_runs(folder)
    repeat = folder/'全样本复跑'
    if repeat.exists():
        require(verify_runs(repeat)==results, 'independent corpus replay failed')
        require(data(repeat/'run.json')['samples']==expected, 'independent replay inputs changed')
    semantics = check_external(folder,second)
    index = checklist(folder, first, second)
    manifest = folder/'验收摘要.json'
    ledger = folder/'逐项验收.tsv'
    if mode == 'seal':
        require(not manifest.exists() and not ledger.exists(), 'already sealed')
        with ledger.open('x') as stream:
            stream.write(index)
    require(ledger.read_text()==index,'checklist or coverage drift')
    # Additional human notes, logs of this verifier and independent approvals
    # live outside the measured set and cannot change a measured outcome.
    ignored = {'验收摘要.json','验收记录.md','复核.log','发布阻塞.log','release-review.json','.DS_Store'}
    files = {str(p.relative_to(folder)):digest(p) for p in sorted(folder.rglob('*'))
             if p.is_file() and p.name not in ignored and p.relative_to(folder).parts[0] != '清单生成'}
    record = {'version':1,'commit':git('rev-parse','HEAD'),'node':subprocess.check_output(['node','-v'],text=True).strip(),
              'checks':224,'runs':results,'compatibility':semantics,'build':build,'evidence':files,
              'external':{str(p.relative_to(design)):digest(p) for p in extra}}
    if mode == 'seal':
        with manifest.open('x') as stream:
            json.dump(record,stream,ensure_ascii=False,indent=2,sort_keys=True)
    require(record == data(manifest), 'source, build, capture or evidence drift')
    if mode == 'release':
        review = folder/'release-review.json'
        require(review.is_file(), 'Missing independent approval file release-review.json')
        require(data(review).get('acceptanceSha256')==digest(manifest), 'approval does not cover this acceptance')
        require(not git('status','--porcelain'), 'release requires clean source')
    print('K1 160 + K2 64 checked, %d samples, %d evidence hashes, %d built modules'%(len(library),len(files),len(build)))
    print(results, semantics)

if __name__=='__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('folder',type=Path)
    group = parser.add_mutually_exclusive_group()
    group.add_argument('--seal',action='store_true')
    group.add_argument('--archives',action='store_true')
    group.add_argument('--negative',action='store_true')
    group.add_argument('--release',action='store_true')
    args = parser.parse_args()
    run(args.folder.resolve(), next((name for name in ('archives','negative','seal','release')
                                     if getattr(args,name)), 'verify'))

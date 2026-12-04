from pathlib import Path
from collections import defaultdict
from shutil import copyfile
from hashlib import sha256
import json
import os
import sys
import re

if len(sys.argv) != 3 or sys.argv[1] not in ('prepare', 'verify'):
    raise SystemExit('Usage: check-pdf-arlington-reopened-witnesses.py prepare|verify PDF_BATCH_DIRECTORY')
action, stage_name = sys.argv[1:]
stage = Path(stage_name).resolve()
proof = stage / 'verified'
audit = proof / 'arlington-frozen-test1'
reopened = proof / 'reopened-grammar'
inputs = reopened / 'inputs'

def load(path):
    return json.loads(path.read_text())

def save(path, value):
    path.write_text(json.dumps(value, indent=2) + '\n')

def norm_ref(value):
    return value and value.replace(' ', ':')

if action == 'prepare':
    inputs.mkdir(parents=True, exist_ok=True)
    bundle = load(audit/'summary.json')['bundleLockSha256']
    credentials = load(proof / 'fixture-credentials.json')
    pairs = defaultdict(list)
    for report in sorted(proof.glob('*/roundtrip.json')):
        contents = load(report)
        if contents['summary'].get('treeLock') != bundle:
            continue
        for row in contents['results']:
            if row['status'] != 'verified':
                continue
            source_hash, later_hash = row['sourceSha256'],row['reopenedSha256']
            later = Path(row['reopened'])
            assert sha256(later.read_bytes()).hexdigest() == later_hash, later
            previous = next((item for item in pairs[source_hash] if item['reopenedSha256'] == later_hash),None)
            history = row.get('reachableHybridTrailers',[])
            retirement = {}
            if row.get('saveBehavior') == 'retired-linearization-and-preserved-catalog-destination':
                original = Path(row['source']).read_bytes()
                assert sha256(original).hexdigest() == source_hash
                with later.open('rb') as file:
                    assert file.read(len(original)) == original
                retirement['retiredLinearization'] = True
            if previous:
                if history and not previous.get('reachableHybridTrailers'):
                    previous.update(reachableHybridTrailers=history,historyReport=str(report.relative_to(stage)))
                previous.update(retirement)
                continue
            target = inputs/(later_hash+'.pdf')
            if not target.exists():
                try:
                    os.link(later,target)
                except OSError:
                    copyfile(later,target)
            if source_hash in credentials:
                credentials.setdefault(later_hash,credentials[source_hash])
            pairs[source_hash].append({
                'report':str(report.relative_to(stage)),
                'reopenedSha256':later_hash,
                'retiredObjects':[norm_ref(ref) for ref in row.get('retiredObjects',[])],
                **retirement,
                **({'reachableHybridTrailers':history} if history else {}),
            })
    save(reopened/'pairs.json',pairs)
    save(reopened/'credentials.json',credentials)
    print({ 'uniqueSources':len(pairs), 'reopenedPdfFiles':len(list(inputs.glob('*.pdf'))) })
else:
    next_audit = reopened/'audit'
    old_summary = load(audit/'summary.json')
    next_summary = load(next_audit/'summary.json')
    for field in ['arlingtonRevision','arlingtonSchemaSha256','bundleLockSha256']:
        assert old_summary[field] == next_summary[field], field
    pairs = load(reopened/'pairs.json')
    source_digest = {record['path']:record['sha256'] for record in load(audit/'samples.json') if record['parsed']}
    next_samples = {record['sha256']:record for record in load(next_audit/'samples.json')}
    assert all(next_samples[pair['reopenedSha256']] for cases in pairs.values() for pair in cases)
    def field_context(row,witness):
        selector=r'(?:\[[^\]]*\]|/[^/]+)$' if row['key']=='*' or re.fullmatch(r'\d+\*?',row['key']) else r'/[^/]+$'
        return re.sub(selector,'',witness['path'])
    def index(directory):
        rows = load(directory/'key-witnesses.json')
        accepted = defaultdict(set)
        for row in rows:
            for witness in row['witnesses']:
                selector=(row['schema'],witness['sample'],field_context(row,witness),witness['version'])
                accepted[selector].add(witness['result'])
        missing = {(w['schema'],w['sample'],w['path'],w['version'])
            for w in load(directory/'required-key-absences.json')}
        return rows,accepted,missing
    prev_rows,prev_verdicts,prev_misses = index(audit)
    next_rows,next_verdicts,next_misses = index(next_audit)
    node_passes = {'basic-checks-pass'}
    def valid(schema,w,verdicts,missing):
        key = (schema,w['sample'],w['path'],w['version'])
        return verdicts[key] == node_passes and key not in missing
    source_samples = {record['path']:record for record in load(audit/'samples.json')}
    def find_pair(witness, get_next, check_hybrid_history=False, check_layout_retirement=False):
        for pair in pairs.get(source_digest[witness['sample']],[]):
            if any(ref in pair['retiredObjects'] for ref in [witness.get('object'),witness.get('container')]):
                continue
            fut = next_samples[pair['reopenedSha256']]
            if not fut['parsed']:
                continue
            if check_layout_retirement and pair.get('retiredLinearization'):
                prev=source_samples[witness['sample']]
                if prev.get('linearizationStatus')=='valid' and fut.get('linearizationStatus') is None and fut['version']==witness['version']:
                    return {'source':witness,'reopened':{'sample':fut['path'],'version':fut['version'],
                        'result':'obsolete-linearization-retired-after-save'},**pair}
            if check_hybrid_history:
                history=next((item for item in pair.get('reachableHybridTrailers',[]) if item['path']==witness['path']),None)
                if history:
                    path=f"file/xref-history[{history['offset']}]/trailer/XRefStm"
                    return {'source':witness,'reopened':{'sample':fut['path'],'path':path,'version':witness['version'],
                        'result':'reachable-historical-hybrid-trailer','streamOffset':history['streamOffset']},**pair}
            linked = get_next(fut['path'])
            for later in linked:
                if later['version'] != witness['version']:
                    continue
                if (later['path']==witness['path']
                    or later.get('object') and later['object']==witness.get('object')
                    or later.get('container') and later['container']==witness.get('container')):
                    return {'source':witness,'reopened':later,**pair}
    next_classes = {row['schema']:row for row in load(next_audit/'dictionary-samples.json')}
    class_proofs={}
    for row in load(audit/'dictionary-samples.json'):
        if row['kind'] != 'dictionary-or-stream':
            continue
        schema=row['schema']
        active=defaultdict(list)
        for witness in next_classes[schema]['witnesses']:
            if valid(schema,witness,next_verdicts,next_misses):
                active[witness['sample']].append(witness)
        class_proofs[schema]=next((pair for witness in row['witnesses']
            if valid(schema,witness,prev_verdicts,prev_misses)
            if (pair:=find_pair(witness,active.__getitem__))),None)
    next_keys={(row['schema'],row['key']):row for row in next_rows}
    key_proofs={}
    for row in prev_rows:
        schema,key=row['schema'],row['key']
        if key=='*' or key[0].isdigit():
            continue
        active=defaultdict(list)
        for witness in next_keys[schema,key]['witnesses']:
            if witness['result'] == 'basic-checks-pass':
                active[witness['sample']].append(witness)
        key_proofs[schema+'.'+key]=next((pair for witness in row['witnesses']
            if witness['result']=='basic-checks-pass'
            if (pair:=find_pair(witness,active.__getitem__,check_hybrid_history=(schema,key)==('FileTrailer','XRefStm'),
                check_layout_retirement=(schema,key)==('LinearizationParameterDict','P')))),None)
    save(reopened/'class-pairs.json',class_proofs)
    save(reopened/'key-pairs.json',key_proofs)
    authoritative_classes={row['schema'] for row in load(proof/'acceptance/class-acceptance.json') if row.get('accepted')}
    authoritative_keys={row['schema']+'.'+row['key'] for row in load(proof/'acceptance/key-acceptance.json') if row.get('accepted')}
    missing=dict(classes=sorted(name for name in authoritative_classes if not class_proofs[name]),
        keys=sorted(name for name in authoritative_keys if not key_proofs[name]))
    save(reopened/'source-passes-without-reopened-match.json',missing)
    print({ 'verifiedClassPairs':sum(bool(pair) for pair in class_proofs.values()), 'verifiedKeyPairs':sum(bool(pair) for pair in key_proofs.values()),
        'classGaps':missing['classes'],'keyGaps':len(missing['keys']) })

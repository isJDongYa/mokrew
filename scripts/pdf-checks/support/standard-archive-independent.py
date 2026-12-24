# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Validate saved candidates in a separate process, without product code or repair."""
from pathlib import Path
import hashlib, json, os, subprocess, sys
from collections import defaultdict

folder = Path(sys.argv[1])
jar = Path(os.environ['MOKREW_VERAPDF_JAR'])
java = os.environ.get('MOKREW_VERAPDF_JAVA','java')
groups = defaultdict(list)
def digest(file):
    return hashlib.sha256(file.read_bytes()).hexdigest()
for proof in sorted(folder.glob('S06-*.json')):
    test=json.loads(proof.read_text())
    for suffix,state in [('in','before'),('out','reopened')]:
        file=folder/(proof.stem+'-'+suffix+'.pdf')
        assert digest(file)==test[state]['hash']
        groups[test['label'][6:]].append(file)
def validate(pair):
    label,files=pair
    cmd=[java,'-Xmx512m','-Djava.awt.headless=true','-jar',str(jar),'--format','json','--flavour',label,*map(str,files)]
    report=subprocess.run(cmd,stdout=subprocess.PIPE,check=False,timeout=170)
    (folder/('independent-'+label+'.json')).write_bytes(report.stdout)
    doc=json.loads(report.stdout)['report']
    assert len(doc['jobs'])==len(files)
    proof={}
    for j in doc['jobs']:
        item=Path(j['itemDetails']['name'])
        assert item in files and item.name not in proof
        [result]=j['validationResult']
        assert result['profileName'].lower().startswith('pdf/a-'+label)
        issues=[str(r['clause'])+'-'+str(r['testNumber']) for r in result['details'].get('ruleSummaries',[]) if r['ruleStatus']=='FAILED']
        proof[item.name]=dict(sha256=digest(item),label=label,compliant=result['compliant'],failed=issues)
    return proof

assert groups
results={key:val for group in map(validate,groups.items()) for key,val in group.items()}
for file,r in sorted(results.items()):
    if file.endswith('-in.pdf'):
        later=results[file[:-7]+'-out.pdf']
        print(file[:-7],r['compliant'],','.join(r['failed']),('→ '+','.join(later['failed'])) if later['failed']!=r['failed'] else '')
(folder/'independent.json').write_text(json.dumps(dict(verifier=digest(jar),results=results),indent=2)+'\n')

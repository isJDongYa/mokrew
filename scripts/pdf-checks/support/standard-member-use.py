# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Reopen changes in an independent reader and verify the delta on the owning dictionary."""
import hashlib
import json
import sys
from pathlib import Path
import pikepdf

sources,report=map(Path,sys.argv[1:3])
manifest=json.loads(Path(__file__).with_name('standard-sources.json').read_text())
summary={}
def inspect(file,record,expected):
    assert hashlib.sha256(file.read_bytes()).hexdigest()==expected
    with pikepdf.open(file,attempt_recovery=False,inherit_page_attributes=False) as document:
        ref=record['owner']
        value=document.get_object((ref['objectNumber'],ref['generationNumber']))
        for key in record['path']: value=value[key if isinstance(key,int) else '/'+key]
        def typed(x):
            if isinstance(x,pikepdf.Stream):return (x.objgen,hashlib.sha256(x.read_raw_bytes()).hexdigest())
            if isinstance(x,pikepdf.Object):return (x.objgen,x.unparse(resolved=True).hex())
            return (type(x).__name__,str(x))
        return {k:typed(v) for k,v in value.items()}
for json_file in report.glob('PDF-S*.json'):
    record=json.loads(json_file.read_text())
    source=record['source']
    descriptor=manifest[record['file']]
    assert descriptor['sha256']==source
    file=sources/descriptor['file']
    original=inspect(file,record,source)
    assert '/'+record['key'] in original
    cases=[]
    for probe in record['probes']:
        modified,restored=(inspect(report/(probe[k]+'.pdf'),record,probe[k]) for k in ['changed','restored'])
        assert restored==original,(record['id'],'restore')
        delta=[k for k in set(original)|set(modified) if original.get(k)!=modified.get(k)]
        assert delta==['/'+probe['selector']],(record['id'],delta)
        assert probe['after']['active']!=record['before']['active']
        cases.append(dict(changedKeys=delta,preservedMember=record['key'],restored=True))
    summary[record['id']]=cases
assert len(summary)==33
(report/'independent.json').write_text(json.dumps(summary,ensure_ascii=False,indent=2))
print(len(summary),'properties',sum(map(len,summary.values())),'selector flips and reversions')

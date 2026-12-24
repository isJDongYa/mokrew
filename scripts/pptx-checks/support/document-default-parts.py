# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Independent reads of table style defaults, MRU, scale and protected settings."""
from collections import Counter
from functools import lru_cache
from hashlib import sha256
import json
from pathlib import Path
import sys
from zipfile import ZipFile
from lxml import etree as xml

sys.path.insert(0, str(Path(__file__).resolve().parent))
from schema_archives import Schemas

folder, installed, alternate = map(Path,sys.argv[1:])
schemas = {family: Schemas(installed, alternate, family) for family in 'ST'}
styles, colors, view = 'ppt/tableStyles.xml', 'ppt/presProps.xml', 'ppt/viewProps.xml'
evidence = {'runs':[], 'probes':{}}
counts = Counter()

@lru_cache(None)
def schema(edition, table):
    source = 'dml-main.xsd' if table else 'pml.xsd'
    return schemas[edition[1]].compile(edition[0], source)[1]

def verify(family,path,root,valid=True):
    for edition in 'EI':
        validator = schema(edition+family,path==styles)
        assert validator.validate(root)==valid, (path,valid,validator.error_log)
        counts['validators']+=1

def node_signature(root):
    return root.tag,sorted(root.attrib.items()),root.text,tuple(node_signature(item) for item in root)

def digest(path):
    return sha256(path.read_bytes()).hexdigest()

def check(zipfile,family):
    result={}
    for part in [styles,colors,view]:
        if part not in zipfile.namelist(): continue
        tree=xml.fromstring(zipfile.read(part))
        verify(family,part,tree)
        result[part]=tree
    return result

for family in 'TS':
    probes=json.loads((folder/(family+'-probes.json')).read_text())
    for case in probes:
        path=folder/case['file']
        assert digest(path)==case['sha256']
        assert len(case['diagnostics'])==2 and all(bool(item)!=case['valid'] for item in case['diagnostics'])
        verify(family,case['path'],xml.parse(str(path)),case['valid'])
        counts['accepted' if case['valid'] else 'rejected']+=1
    evidence['probes'][family]=probes
for item in sorted(folder.glob('P???-*.json')):
    report=json.loads(item.read_text())
    key=report['id']
    family='S' if report['strict'] else 'T'
    original=folder/(key+'-source.pptx')
    assert digest(original)==report['source']
    with ZipFile(original) as initial:
        baseline=check(initial,family)
        for entry in report['writes']:
            target=folder/entry['file']
            assert digest(target)==entry['sha256']
            with ZipFile(target) as updated:
                diff=set(initial.namelist()) ^ set(updated.namelist())
                diff.update(k for k in initial.namelist() if k in updated.namelist() and updated.read(k)!=initial.read(k))
                assert sorted(diff)==entry['changed']
                saved=check(updated,family)
                if view in diff and key.endswith('zoom'):
                    for tag in ['sx','sy']:
                        assert saved[view].find('.//{*}slideViewPr//{*}'+tag).attrib=={'n':'174','d':'100'}
                    for tag in ['notesTextViewPr','normalViewPr','gridSpacing']:
                        assert node_signature(saved[view].find('{*}'+tag))==node_signature(baseline[view].find('{*}'+tag))
                if styles in diff:
                    root=saved[styles]
                    assert root.get('def')==entry['state']['style']
                    if styles in baseline:
                        assert [node_signature(n) for n in root]==[node_signature(n) for n in baseline[styles]]
                    palette=saved[colors].find('{*}clrMru')
                    assert palette is not None
                    assert [n.get('val') for n in palette]==(['000000','ABCDEF','FFFFFF'] if entry['stage']=='edit' else [])
                    if colors in baseline:
                        for key_tag in ['extLst','showPr','prnPr','htmlPubPr','webPr']:
                            start,final=[d[colors].find('{*}'+key_tag) for d in (baseline,saved)]
                            if start is not None: assert node_signature(start)==node_signature(final)
                            else: assert final is None
                if report.get('protectedFile'):
                    assert initial.read('ppt/presentation.xml')==updated.read('ppt/presentation.xml')
                    counts['protected']+=1
                if colors in diff and styles not in diff:
                    expected='0' if key in ['P196-advice','P196-combined'] else '1'
                    assert saved[colors].find('.//{*}readonlyRecommended').get('val')==expected
                    if view in diff: assert saved[view].find('.//{*}slideViewPr//{*}sx').get('n')=='179'
                counts['outputs']+=1
        counts['inputs']+=1
        evidence['runs'].append(report)
assert counts['inputs']==18 and counts['outputs']==56 and counts['protected']==12
evidence['counts']=counts
(folder/'standard-document-defaults.json').write_text(json.dumps(evidence,ensure_ascii=False,indent=2)+'\n')
print(counts)

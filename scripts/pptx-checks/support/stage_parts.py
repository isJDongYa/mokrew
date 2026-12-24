# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Inspect ordered object identity and physical XML changes between adjacent stored stages."""
from collections import Counter
import json
from zipfile import ZipFile
from lxml import etree as ET
import paired_text as nodes
import paired_opc as opc
from paired_packages import digest as sha, dump, guard, inspect_parts, read_package


def read_record(directory, digest, suffix='.json'):
    path = directory / (digest + suffix)
    data = path.read_bytes()
    guard(sha(data) == digest, 'Archived receipt mismatch')
    return json.loads(data)


def closed(path, expected):
    package = read_package(path, expected)
    census = inspect_parts(package)
    view, graph = opc.inspect_package(package, census)
    return census, view, graph, nodes.snapshot(package)


def residual(a,b):
    """QName ordinal changes at a physical path. No inference of node identity here."""
    def flatten(raw):
        out = {}
        def walk(n,address):
            seen = Counter()
            tags = []
            for sub in n:
                if not isinstance(sub.tag,str):
                    continue
                seen[sub.tag]+=1
                tags.append(sub.tag)
                walk(sub,address+'/'+sub.tag+'['+str(seen[sub.tag])+']')
            attrs = dict(n.attrib)
            if n.text is not None and (n.text.strip() or not tags):
                attrs['#text']=n.text
            attrs['#childOrder']=tags
            out[address]=attrs
        root=ET.fromstring(raw,parser=opc.parser)
        walk(root,root.tag)
        return out
    x,y = flatten(a),flatten(b)
    result=[]
    for k in sorted(x.keys()|y.keys()):
        before,after = x.get(k,{}),y.get(k,{})
        if before!=after:
            result.append([k,{name:[sha(dump(d[name])) if name in d else None for d in [before,after]]
                              for name in sorted(before.keys()|after.keys()) if before.get(name)!=after.get(name)}])
    return result


def paths(a,b):
    with ZipFile(a) as z1, ZipFile(b) as z2:
        left,right=[{k:sha(z.read(k)) for k in z.namelist()} for z in [z1,z2]]
        changed=sorted(k for k in left.keys()|right.keys() if left.get(k)!=right.get(k))
        directories=[k for k in changed if k.endswith('/')]
        changed=[k for k in changed if k not in directories]
        return dict(before=left, after=right, changed=changed,directoryMarkers=directories,
                    xml={k:residual(z1.read(k),z2.read(k)) for k in changed
                         if k in left and k in right and k.endswith(('.xml','.rels'))})


def locked_siblings(left,right):
    # Replaying an edit deliberately changes the target body. Require the full
    # ordered set of identities, object families and table/channel addresses.
    def identity(n):
        return (n['kind'],n['key'],n.get('type'),n.get('content'))
    keys=list(map(identity,left))
    guard(keys==list(map(identity,right)) and len(set(keys))==len(keys),'ordered node keys differ')
    return zip(left,right,strict=True)


def compare_nodes(a,b,method,stats,path=''):
    # Use the common field-level analysis, including direct format signatures.
    step=nodes.compare(dict(a,children=[]),dict(b,children=[]),method,stats,path)
    for i,(left,right) in enumerate(locked_siblings(a['children'],b['children']),1):
        pair=compare_nodes(left,right,'ordered-parent-kind-key-type-content',stats,path+'/'+str(i))
        pair.update(position=[i,i],relativeOrderChanged=False)
        step['children'].append(pair)
    return step

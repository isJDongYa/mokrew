# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Independent comparison of artifacts from the PDF field exercise.

The external reader is used only against immutable input and output copies.
No recovery, writing, editing, rendering or binding to a live document.
"""
from hashlib import sha256
from pathlib import Path
import io
from decimal import Decimal
import json
import sys

import pikepdf


def digest(data):
    return sha256(data).hexdigest()


def require(condition, message):
    if not condition:
        raise ValueError(message)


def part(parent, key):
    return parent[key if isinstance(key, int) else '/' + key]


def describe(value):
    if isinstance(value, pikepdf.Stream):
        snapshot = value.stream_dict.unparse() + b'\0' + value.read_raw_bytes()
    elif isinstance(value, pikepdf.Object):
        snapshot = value.unparse(resolved=True)
    else:
        snapshot = str(value).encode()
    return dict(objgen=list(getattr(value, 'objgen', (0, 0))), sha256=digest(snapshot),
                kind=getattr(value, '_type_name', type(value).__name__))


def raw_entry(pdf, rule):
    # The Python scalar API drops object identity on indirect numbers. Keep
    # PDF references separate from numerical values in the JSON object table.
    stream = io.BytesIO()
    pdf.write_qpdf_json(stream, decode_level=pikepdf.StreamDecodeLevel.none,
                        json_stream_data=pikepdf.JSONStreamData.none)
    table = json.loads(stream.getvalue(), parse_float=Decimal)['qpdf'][1]
    ref = rule['owner']
    entry = table['obj:%d %d R' % (ref['objectNumber'], ref['generationNumber'])]
    obj = entry['value'] if 'value' in entry else entry['stream']['dict']
    for key in rule['path'][:-1]:
        obj = part(obj, key)
    return (part(obj, rule['path'][-1]) if rule['path'] else obj), table


def inspect(folder, file_id, rule, probe=None, absent=False,expected=True):
    file = folder / (file_id + '.pdf')
    require(digest(file.read_bytes()) == file_id, 'file digest')
    with pikepdf.Pdf.open(file, attempt_recovery=False, inherit_page_attributes=False) as pdf:
        owner = rule['owner']
        root = pdf.get_object((owner['objectNumber'], owner['generationNumber']))
        for key in rule['path'][:-1]:
            root = part(root, key)
        if probe:
            def compare(got,value):
                if isinstance(value,dict) and value.get('kind')=='name':
                    return str(got)=='/'+value['value']
                if isinstance(value,dict) and value.get('kind')=='dict':
                    return all(compare(part(got,k),v) for k,v in value['entries'].items())
                if isinstance(value,list):
                    return list(got)==value
                if isinstance(value,str):return str(got)==value
                if isinstance(value,bool):return got is value
                return got==value
            require(compare(part(root,probe),expected),'sibling edit not found')
        key = rule['path'][-1]
        if absent:
            if isinstance(key, int):
                require(key >= len(root), 'omitted position still present')
            else:
                require('/' + key not in root, 'omitted key still present')
            return 'absent'
        return describe(part(root, key))


def numeric_projection(files, file_id, rule, indirect):
    with pikepdf.Pdf.open(files / (file_id + '.pdf'), attempt_recovery=False, inherit_page_attributes=False) as pdf:
        raw, table = raw_entry(pdf, rule)
        if indirect:
            require(isinstance(raw, str) and 'obj:' + raw in table, 'missing reference')
            return raw, table['obj:' + raw]['value']
        return None, raw


def position_values(files, hash_id, rule):
    path = files / (hash_id + '.pdf')
    require(digest(path.read_bytes()) == hash_id, 'container digest')
    with pikepdf.Pdf.open(path, attempt_recovery=False, inherit_page_attributes=False) as pdf:
        raw, table = raw_entry(pdf, {**rule, 'path': rule['path'][:-1]})
        return raw, table


def verify_container(files, case):
    rule = case['rule']
    change = case['mutation']['typedEdit']
    key = change['key']
    original, table = position_values(files, case['sample'], rule)
    current, updated = position_values(files, case['output'], rule)
    if change['mode'] == 'promote':
        ref = change['ref']
        token = '%d %d R' % (ref['objectNumber'], ref['generationNumber'])
        require(part(current, key) == token and 'obj:' + token not in table, 'expected fresh reference')
        resolved = updated['obj:' + token]['value']
        require(resolved == part(original, key), 'changed value at promoted entry')
        current[key if isinstance(key, int) else '/' + key] = resolved
    elif change['mode']=='redirect':
        def token(x):
            return '%d %d R' % (x['objectNumber'],x['generationNumber'])
        source,target=token(change['from']),token(change['ref'])
        require(source==part(original,key) and target==part(current,key) and 'obj:'+target not in table,'wrong redirect')
        require(table['obj:'+source]==updated['obj:'+target],'changed object content')
        if 'stream' in table['obj:'+source]:
            data=[]
            for side,ref in [('sample',change['from']),('output',change['ref'])]:
                with pikepdf.Pdf.open(files/(case[side]+'.pdf'),attempt_recovery=False) as pdf:
                    data.append(pdf.get_object((ref['objectNumber'],ref['generationNumber'])).read_raw_bytes())
            require(data[0]==data[1],'changed stream bytes')
        current[key if isinstance(key,int) else '/'+key]=source
    elif change['mode']=='extension-level':
        body=part(current,key)
        require(body['/ExtensionLevel']==2 and part(original,key)['/ExtensionLevel']==1,'extension level')
        body['/ExtensionLevel']=1
    elif change['mode']=='retain-ref':
        target=change['ref']
        token='%d %d R' % (target['objectNumber'],target['generationNumber'])
        require(part(original,change['slot'])==token and 'obj:'+token in table,'missing original target')
        require(table['obj:'+token]==updated['obj:'+token],'referenced content changed')
        with pikepdf.Pdf.open(files/(case['output']+'.pdf'),attempt_recovery=False,inherit_page_attributes=False) as pdf:
            require(part(pdf.Root,key).objgen==(target['objectNumber'],target['generationNumber']),'catalog target differs')
        with pikepdf.Pdf.open(files/(case['sample']+'.pdf'),attempt_recovery=False,inherit_page_attributes=False) as pdf:
            require('/'+key not in pdf.Root,'unexpected existing key')
    elif change['mode'] == 'append':
        added = current.pop()
        ref = change['ref']
        token = '%d %d R' % (ref['objectNumber'], ref['generationNumber'])
        require(added == token and 'obj:' + added in table, 'additional target missing')
        require(updated['obj:' + added] == table['obj:' + added], 'added object mutated')
    elif change['mode'] == 'direct-number':
        require(current[key] == change['to'] and original[key] == change['from'], 'direct integer value')
        current[key] = original[key]
    elif change['mode'] == 'alias':
        alias = current.pop('/' + key)
        require(alias == part(original, change['first']), 'incorrect alias')
    else:
        raise ValueError('unsupported typed edit')
    require(current == original, 'changed sibling')
    missing, _ = position_values(files, case['omission']['sha256'], rule)
    slot = rule['path'][-1]
    if isinstance(slot, int):
        if rule['required']:
            expected = original[:slot] + original[slot + 1:]
        else:
            expected = original[:case['mutation']['omitFrom']]
    else:
        expected = dict(original)
        del expected['/' + slot]
    require(missing == expected, 'omitted the wrong entry')
    invalid, _ = position_values(files, case['incorrect']['sha256'], rule)
    require(type(part(invalid, slot)) is not type(part(original, slot)) or
            part(invalid, slot) != part(original, slot), 'wrong type unchanged')
    if 'versionControl' in case:
        disabled, _ = position_values(files, case['versionControl']['sha256'], rule)
        require(disabled == original, 'version change affected field')
    controls={}
    for kind in ['reference','enumeration','relation']:
        if kind not in case:
            continue
        trial=case[kind]
        code=trial['strict']
        altered,table=position_values(files,trial['sha256'],rule)
        if code=='pdf-field.unresolved-reference':
            # qpdf omits dictionary entries that point to missing objects.
            # Inspect the physical reference with a second independent reader.
            from pypdf import PdfReader
            from pypdf.generic import IndirectObject
            reader=PdfReader(files/(trial['sha256']+'.pdf'),strict=True)
            parent=reader.get_object(IndirectObject(rule['owner']['objectNumber'],rule['owner']['generationNumber'],reader))
            for step in rule['path'][:-1]:
                parent=part(parent,step)
            bad=parent.raw_get('/'+slot) if isinstance(slot,str) else parent[slot]
            require(isinstance(bad,IndirectObject) and bad.idnum not in reader.xref.get(bad.generation,{})
                    and bad.idnum not in reader.xref_objStm,'missing object actually resolves')
            controls[kind]=code
            continue
        raw=part(altered,slot)
        token=isinstance(raw,str) and raw.endswith(' R') and raw[0].isdigit()
        entry=table.get('obj:'+raw) if token else None
        resolved=entry.get('value') if entry else raw
        if code=='pdf-field.reference-form':
            indirect=rule['alternatives'][0]['indirect']
            require((indirect=='required' and not token) or (indirect=='forbidden' and entry),'incorrect reference form')
        elif code=='pdf-field.value':
            alt=rule['alternatives'][0]
            if 'child' in alt:
                require('/'+alt['child']['key'] not in resolved,'dependent key was not removed')
            elif alt.get('itemCounts'):
                require(len(resolved) not in alt['itemCounts'],'expected an invalid tuple length')
            elif alt.get('minimum') is not None:
                require(resolved<alt['minimum'],'expected a value below the lower bound')
            else:
                require(resolved in ('/XXOutsideEnumeration',-987654),'invalid enumeration probe')
        elif code=='pdf-field.count':
            address=rule['countLike']
            other,_=position_values(files,trial['sha256'],{**address,'path':address['path']+[0]})
            require(len(resolved)!=len(other),'matching coordinate count')
        elif code=='pdf-field.bounds':
            require(altered[slot//2*2]>altered[slot//2*2+1],'Lab bounds not reversed')
        elif code=='pdf-field.mutually-exclusive':
            address=rule['forbiddenWhen']['address']
            other,_=position_values(files,trial['sha256'],{**address,'path':address['path']+[0]})
            require(other=='/AppDefault' and altered==original,'enforcement control changed')
        elif code=='pdf-field.member-length':
            require(len(altered)==2 and altered==original[:2],'annotation color control not a pair')
        else:
            raise ValueError('unverified control '+code)
        controls[kind]=code
    return dict(change=change, input=part(original, slot), omitted=True,
                invalid=part(invalid, slot), controls=controls, verified=True)


def verify_inheritance(files, case):
    rule = case['rule']
    inheritance = case['inheritance']
    d = inheritance['descriptor']
    key = rule['path'][0]
    for which in ['output', 'wrongParent']:
        digest_id = inheritance[which]
        path = files / (digest_id + '.pdf')
        require(digest(path.read_bytes()) == digest_id, 'ancestor file digest')
        with pikepdf.Pdf.open(path, attempt_recovery=False, inherit_page_attributes=False) as pdf:
            leaf = pdf.get_object((d['leaf'], 0))
            require('/' + key not in leaf, 'local field still present')
            require(leaf.Parent.objgen == (d['parent'], 0), 'owner chain')
            require(leaf.objgen in [obj.objgen for obj in leaf.Parent.Kids], 'no reverse relationship')
            sibling = pdf.get_object((d['sibling'], 0))
            require(sibling.Parent.objgen == leaf.Parent.objgen, 'sibling outside branch')
            actual = part(leaf.Parent, key)
            if which == 'wrongParent':
                require(actual is False, 'wrong parent type not written')
            else:
                parent = describe(actual)
                sibling_hash = describe(sibling)
    with pikepdf.Pdf.open(files / (case['sample'] + '.pdf'), attempt_recovery=False, inherit_page_attributes=False) as pdf:
        leaf = pdf.get_object((d['leaf'], 0))
        require('/' + key in leaf, 'local field missing')
        require(describe(part(leaf.Parent, key)) == parent, 'changed source value')
        require(describe(pdf.get_object((d['sibling'], 0))) == sibling_hash, 'sibling changed')
    return dict(parent=parent, sibling=sibling_hash, inherited=True)


def verify_annotation_condition(files, case):
    key, proof, rule = case['key'], case['condition'], case['rule']
    def inspect_copy(token):
        path = files / (token + '.pdf')
        require(digest(path.read_bytes()) == token, 'annotation file digest')
        with pikepdf.Pdf.open(path, attempt_recovery=False, inherit_page_attributes=False) as pdf:
            record = pdf.get_object((rule['owner']['objectNumber'], rule['owner']['generationNumber']))
            require(any(obj.objgen == record.objgen for page in pdf.pages for obj in page.get('/Annots', [])),
                    'lost annotation')
            if key == 'AP':
                rect = list(record.Rect)
                active = rect[0] != rect[2] or rect[1] != rect[3]
                require(case['at']['version'] >= 2, 'appearance does not require version 2.0')
            elif key == 'IRT':
                active = '/RT' in record
                if '/IRT' in record:
                    require(record.IRT.objgen != record.objgen and '/Subtype' in record.IRT, 'broken reply')
            else:
                require(key == 'AS', 'invalid annotation condition')
                buckets = [record.AP.get('/' + k) for k in ['N','R','D']]
                states = [bucket for bucket in buckets if isinstance(bucket, pikepdf.Dictionary)]
                active = any(len(bucket) > 0 for bucket in states)
                if '/AS' in record:
                    for bucket in states:
                        require(str(record.AS) in bucket, 'state mismatch')
            return active, '/' + key in record
    require(inspect_copy(case['sample']) == (True, True), 'original condition')
    require(inspect_copy(case['output']) == (True, True), 'original condition changed')
    require(inspect_copy(case['omission']['sha256']) == (True, False), 'required missing')
    require(inspect_copy(proof['neutral']) == (False, True), 'neutral condition')
    require(inspect_copy(proof['output']) == (False, False), 'optional missing')
    return dict(trigger=proof['trigger'], trueBranch=True, falseBranch=True)


def verify_tree(files,case):
    rule=case['rule']
    numeric=rule['tree']=='number-tree'
    key='/Nums' if numeric else '/Names'
    def leaves(token,invalid=False):
        with pikepdf.open(files/(token+'.pdf'),attempt_recovery=False,inherit_page_attributes=False) as pdf:
            ref=rule['owner']
            root=pdf.get_object((ref['objectNumber'],ref['generationNumber']))
            for step in rule['path']:root=part(root,step)
            if invalid:
                require(len(root[key])==1,'odd pair control not present')
                return
            results=[]
            seen=set()
            def walk(node,depth):
                require(depth<=40,'tree too deep')
                if node.objgen[0]:
                    require(node.objgen not in seen,'repeated node')
                    seen.add(node.objgen)
                if '/Kids' in node:
                    require(key not in node,'ambiguous tree node')
                    for child in node.Kids:walk(child,depth+1)
                else:
                    values=node[key]
                    require(len(values)%2==0,'unpaired key')
                    for idx in range(0,len(values),2):
                        item=values[idx+1]
                        ident=getattr(item,'objgen',(0,0))
                        link='%d:%d'%ident if ident[0] else None
                        results.append((int(values[idx]) if numeric else bytes(values[idx]).decode('latin1'),link))
            walk(root,0)
            return results
    values=leaves(case['sample'])
    require(values==leaves(case['output']),'tree entries changed')
    require(values==[(v['key'],v.get('ref')) for v in case['choice']['leaves']],'leaf reference mismatch')
    leaves(case['treeControl']['sha256'],True)
    return dict(count=len(values),first=values[0],last=values[-1])

def verify_dependency(files, case):
    key, rule, proof = case['key'], case['rule'], case['dependency']
    def examine(token,variant):
        path=files/(token+'.pdf')
        require(digest(path.read_bytes())==token,'trigger control checksum')
        with pikepdf.Pdf.open(path,attempt_recovery=False,inherit_page_attributes=False) as pdf:
            ref=rule['owner']
            obj=pdf.get_object((ref['objectNumber'],ref['generationNumber']))
            for step in rule['path'][:-1]:
                obj=part(obj,step)
            effective=max(float(pdf.pdf_version),float(str(pdf.Root.get('/Version','/1.0'))[1:]))
            state=variant.get('state',{})
            require(effective==state.get('version',case['before']['version']),'effective version')
            def evaluate(test):
                if 'any' in test:return any(map(evaluate,test['any']))
                if 'all' in test:return all(map(evaluate,test['all']))
                if 'not' in test:return not evaluate(test['not'])
                if 'version' in test:
                    return {'since':effective>=test['number'],'before':effective<test['number'],
                            'exact':effective==test['number']}[test['version']]
                if 'tagged' in test:return bool(pdf.Root.get('/MarkInfo',{}).get('/Marked',False))==test['tagged']
                if 'standardFont' in test:
                    roots=['Times-Roman','Times-Bold','Times-Italic','Times-BoldItalic','Symbol','ZapfDingbats']
                    roots += [f+s for f in ['Helvetica','Courier'] for s in ['','-Bold','-Oblique','-BoldOblique']]
                    return (str(obj.Subtype)=='/Type1' and str(obj.BaseFont)[1:] in roots)==test['standardFont']
                v=obj.get('/'+test['key'])
                if 'compare' in test:
                    return v is not None and (v>=test['value'] if test['compare']=='ge' else v<=test['value'])
                if 'equals' not in test:return v is not None
                if isinstance(test['equals'],str):return str(v)=='/'+test['equals']
                return test['equals']==v
            required=evaluate(rule['requiredWhen']) if 'requiredWhen' in rule else None
            field=obj.get('/'+key)
            error=variant.get('code')
            if error=='pdf-field.missing-required':
                require(required is True and field is None,'required control not triggered')
            elif 'origin' in variant:
                require(required is False and field is None,'optional control not off')
                if variant['origin']=='default':require(variant['fallback']==rule['defaultValue'],'default')
            else:
                require(field is not None,'missing target')
                if 'required' in variant:require(required==variant['required'],'condition')
            if error=='pdf-field.bounds':require(obj['/min']>obj['/max']>=0,'zoom order')
            if error=='pdf-field.dimensions':require(len(field)==2 and min(field)<=0,'illegal dimension')
            if error=='pdf-field.mutually-exclusive':
                require(state['peer'] in rule['excludes'] and '/'+state['peer'] in obj,'exclusive peer missing')
            if error=='pdf-field.reference-form' or variant.get('direct'):
                raw,table=raw_entry(pdf,rule)
                require(isinstance(raw,dict) and (effective>=2)==bool(variant.get('direct')),'inline descriptor')
            if rule.get('simpleFontWidths') and field is not None:
                require((len(field)==obj.LastChar-obj.FirstChar+1)==(error!='pdf-field.width-count'),'width count')
            return dict(version=effective,required=required,present=field is not None,error=error)
    original=examine(case['sample'],{})
    require(original['required']==proof.get('active'),'original trigger')
    results=[examine(item['sha256'],item) for item in proof['variants']]
    if 'requiredWhen' in rule:
        require({r['required'] for r in results if not r['present']}=={True,False},'missing trigger branch')
    return dict(original=original,variants=results)


def verify_signature(files, case):
    key, rule, sig = case['key'], case['rule'], case['signature']
    def extract(token):
        path=files/(token+'.pdf')
        require(digest(path.read_bytes()) == token,'signature variant digest')
        with pikepdf.open(path, attempt_recovery=False,inherit_page_attributes=False) as pdf:
            obj=pdf.get_object((rule['owner']['objectNumber'],rule['owner']['generationNumber']))
            raw,table=raw_entry(pdf,rule)
            record=table['obj:%d %d R'%obj.objgen]['value']
            pointer=isinstance(raw,str) and 'obj:'+raw in table
            return record, pointer, table['obj:'+raw]['value'] if pointer else raw
    entry,ref,val=extract(case['sample'])
    pairs=entry['/ByteRange']
    require(not ref and pairs==sig['range'] and pairs[2]+pairs[3]==sig['coverageEnd'],'original range')
    record,ref,actual=extract(case['reference']['sha256'])
    require(ref and actual==val and '/ByteRange' in record,'indirect with range')
    if key!='ByteRange':
        record,ref,actual=extract(sig['withoutRange'])
        require(ref and actual==val and '/ByteRange' not in record,'indirect without range')
    else:
        for tag, expected in [('odd',[0,1,2]),('negative',[0,-1,2,3]),('fractional',[0,1.5,2,3])]:
            require(extract(sig[tag])[2]==expected,'invalid range pairs')
    if key=='Contents':
        start,end=pairs[1:3]
        contents=(files/(case['sample']+'.pdf')).read_bytes()[start:end]
        require(contents[:1]==b'<' and contents[-1:]==b'>' and
                digest(bytes.fromhex(contents[1:-1].decode('ascii')))==sig['contentsHash'],'signature hex')
        changed=(files/(sig['literal']+'.pdf')).read_bytes()
        require(digest(changed)==sig['literal'] and changed[start:end]==b'('+contents[1:-1]+b')','literal token')
        require(extract(sig['literal'])[2]!=val,'literal parsed as hex')
    if 'switched' in sig:
        other,ref,actual=extract(sig['switched'])
        timestamp=entry['/SubFilter']=='/ETSI.RFC3161'
        require(actual==val and not ref and (other['/SubFilter']=='/ETSI.RFC3161')!=timestamp,'subfilter')
        require(sig['member']['ignored']==(timestamp or key=='R') and
                sig['switchedMember']['ignored']==(not timestamp or key=='R'),'ignored status')
    if rule.get('standardSignatureFilter'):
        for tag in ('pades','noPades'):
            require(extract(sig[tag])[2]=='/ETSI.CAdES.detached','PAdES control')
            with pikepdf.open(files/(sig[tag]+'.pdf'),attempt_recovery=False) as pdf:
                require(pdf.pdf_version=='1.7' and ('/Extensions' in pdf.Root)==(tag=='pades'),'PAdES version')
                if tag=='pades':
                    require(pdf.Root.Extensions.ESIC.ExtensionLevel==1,'PAdES level')
    if key=='Cert':
        require(entry['/SubFilter']=='/adbe.x509.rsa_sha1','legacy signature')
        inspect(files,sig['certOptional'],rule,absent=True)
        require(inspect(files,sig['certOptional'],dict(rule,path=['SubFilter']))==
                describe(pikepdf.Name('/adbe.pkcs7.detached')),'certificate condition')
    if 'enumeration' in case:
        require(extract(case['enumeration']['sha256'])[2]!=val,'unchanged enumeration')
    return dict(key=key,range=pairs,invalidReference=True,ignored=sig['member']['ignored'])


def verify_brotli_extension(files,case):
    # The other reader cannot open a Brotli-compressed cross-reference stream.
    # Validate both the direct object representation and the resolved data.
    import pypdf
    from pypdf.generic import IndirectObject,BooleanObject,NameObject,TextStringObject
    rule=case['rule']
    require(rule['path'][0]=='Extensions' and case['before']['version']==2,'wrong extension scope')
    def lookup(token,omitted=False,sibling=False):
        path=files/(token+'.pdf')
        require(digest(path.read_bytes())==token,'file digest')
        pdf=pypdf.PdfReader(path,strict=True)
        owner=rule['owner']
        ref=IndirectObject(owner['objectNumber'],owner['generationNumber'],pdf)
        node=pdf.get_object(ref)
        for key in rule['path'][:-1]: node=part(node,key)
        if sibling:
            other=part(node,case['mutation']['sibling'])
            if case['mutation'].get('probe'):
                require(str(other['/Type'])=='/DeveloperExtensions' and int(other['/ExtensionLevel'])==1 and
                        str(other['/BaseVersion'])=='/1.7','extension sibling changed')
            else: require(isinstance(other,BooleanObject) and other.value,'missing sibling')
        key='/'+rule['path'][-1]
        if omitted:
            require(key not in node,'extension not omitted')
            return
        return node.raw_get(key)
    original=lookup(case['sample'])
    after=lookup(case['output'],sibling=True)
    require(type(original)==type(after) and original==after,'extension changed')
    expected=case['before']['value']
    if isinstance(expected,dict):
        require(isinstance(original,NameObject) and str(original)=='/'+expected['value'],'wrong extension name')
    else:
        require(isinstance(original,TextStringObject) and str(original)==expected,'wrong extension string')
    lookup(case['omission']['sha256'],omitted=True)
    bad=lookup(case['incorrect']['sha256'])
    require(isinstance(bad,BooleanObject) and not bad.value,'wrong-type control')
    alt=lookup(case['reference']['sha256'])
    require(isinstance(alt,IndirectObject) and alt.get_object()==original,'wrong indirect control')
    if 'enumeration' in case:
        require(str(lookup(case['enumeration']['sha256']))=='/XXOutsideEnumeration','enum control')
    return dict(reader='pypdf '+pypdf.__version__,strict=True,value=str(original),direct=True,negativeReference=True)


def verify(folder, case):
    files, rule = folder / 'files', case['rule']
    if case['mutation'].get('typedEdit'):
        return verify_container(files, case)
    if rule['path'][:1]==['Extensions'] and b'/BrotliDecode' in (files/(case['sample']+'.pdf')).read_bytes():
        return verify_brotli_extension(files,case)
    before = inspect(files, case['sample'], rule)
    after = inspect(files, case['output'], rule, case['mutation'].get('sibling'),expected=case['mutation'].get('probe',True))
    if case.get('protection'):
        preserved = files / (case['sample'] + '-preserved.pdf')
        require(case['sample'] == case['output'] == digest(preserved.read_bytes()), 'signed bytes changed')
        with pikepdf.Pdf.open(preserved, attempt_recovery=False, inherit_page_attributes=False) as pdf:
            owner = rule['owner']
            current = pdf.get_object((owner['objectNumber'], owner['generationNumber']))
            for key in rule['path']:
                current = part(current, key)
            require(describe(current) == before, 'signed entry changed')
    indirect = case['before']['indirect']
    if before != after or (before['objgen'][0] > 0) != indirect:
        require(before['objgen'] == after['objgen'] == [0, 0], 'object identity changed')
        original = numeric_projection(files, case['sample'], rule, indirect)
        current = numeric_projection(files, case['output'], rule, indirect)
        require(original == current and original[1] is not None, 'resolved value changed')
        if indirect:
            before['objgen'] = list(map(int, original[0].split()[:2]))
        before['comparison'] = 'numeric object equality'
        before['savedSha256'] = after['sha256']
    require((before['objgen'][0] > 0) == indirect, 'reference form')
    if case['before']['indirect']:
        ref = case['before']['raw']['value']
        require(before['objgen'] == [ref['objectNumber'], ref['generationNumber']], 'target object identity')
    if 'versionControl' in case:
        disabled = inspect(files, case['versionControl']['sha256'], rule)
        require(disabled['sha256'] == before['sha256'], 'version control altered the target field')
    if case.get('incorrect',{}).get('structural'):
        # libqpdf normalizes the Catalog Type when a document is opened and
        # requires a usable Pages root. Inspect the original tokens instead.
        from pypdf import PdfReader
        from pypdf.generic import BooleanObject,DictionaryObject,IndirectObject
        results={}
        owner=rule['owner']
        for variant in ('omission','incorrect','enumeration','reference'):
            if variant not in case:continue
            token=case[variant]['sha256']
            path=files/(token+'.pdf')
            require(digest(path.read_bytes())==token,'page probe digest')
            pdf=PdfReader(path,strict=True)
            parent=pdf.get_object(IndirectObject(owner['objectNumber'],owner['generationNumber'],pdf))
            key='/'+rule['path'][0]
            if variant=='omission':
                require(key not in parent,'page omission not present')
            else:
                field=parent.raw_get(key)
                if variant=='incorrect':require(isinstance(field,BooleanObject),'page type probe not boolean')
                if variant=='reference':require(isinstance(field,DictionaryObject),'page reference probe not direct')
                if variant=='enumeration':
                    if key=='/Type':require(str(field)=='/XXOutsideEnumeration','page type probe')
                    elif key=='/Kids':require(len(field)==0,'empty Kids probe')
                    else:require(float(field)<0,'negative number probe')
            results[variant]=True
        return dict(value=before,pageControls=results)
    if rule.get('streamLength'):
        limits=case['boundary']
        for token in ('sample','output'):
            with pikepdf.open(files/(case[token]+'.pdf'),attempt_recovery=False) as pdf:
                owner=rule['owner']
                stream=pdf.get_object((owner['objectNumber'],owner['generationNumber']))
                body=stream.read_raw_bytes()
                require(digest(body)==limits['data'] and len(body)==int(stream.Length)==limits['length'],'encoded length mismatch')
        for variant in ('omission','incorrect','boundary'):
            item=case[variant]
            data=(files/(item['sha256']+'.pdf')).read_bytes()
            require(digest(data)==item['sha256'],'malformed file digest')
            pos=item['source']['at']
            expected={'omission':'/XXLen_ '+str(limits['length']),'incorrect':'/Length[]',
                      'boundary':'/Length '+('0' if limits['length'] else '2')}[variant]
            require(data[pos:].startswith(expected.encode('ascii')),'physical malformed length')
            start=data.index(b'\nstream\n',pos)+8
            end=start+limits['length']
            require(digest(data[start:end])==limits['data'] and data[end:end+10]==b'\nendstream','malformed trial changed payload')
        return dict(value=before,encoded=limits['length'],rawDigest=limits['data'],malformed=3)
    omitted = inspect(files, case['omission']['sha256'], rule, absent=True)
    invalid = inspect(files, case['incorrect']['sha256'], rule)
    require(invalid != before, 'negative control did not change')
    result = dict(value=before, omission=omitted, invalid=invalid)
    if rule.get('inheritedDefaults') or rule.get('defaultFrom') and rule['path'][-1]=='ca':
        with pikepdf.Pdf.open(files/(case['omission']['sha256']+'.pdf'),attempt_recovery=False,inherit_page_attributes=False) as pdf:
            owner=rule['owner']
            node=pdf.get_object((owner['objectNumber'],owner['generationNumber']))
            if rule.get('inheritedDefaults'):
                def inherited(key):
                    record=node
                    seen=set()
                    while record is not None:
                        require(record.objgen not in seen,'cycle')
                        seen.add(record.objgen)
                        if '/'+key in record:
                            return [float(v) for v in record['/'+key]]
                        record=record.get('/Parent')
                expected=inherited('CropBox') or inherited('MediaBox')
            else:
                for key in rule['path'][:-1]:
                    node=part(node,key)
                expected=float(node.get('/CA',1))
            require(case['omission']['value']==expected,'resolved default')
            result['default']=expected
    if 'dependency' in case:result['dependency']=verify_dependency(files,case)
    if 'signature' in case:result['signature']=verify_signature(files,case)
    if rule.get('tree'):result['leaves']=verify_tree(files,case)
    if 'condition' in case:
        result['condition'] = verify_annotation_condition(files, case)
    if 'inheritance' in case:
        result['inheritance'] = verify_inheritance(files, case)
    return result


def main(folder):
    checks = json.loads((folder / 'summary.json').read_text())
    result = dict(reader='pikepdf ' + pikepdf.__version__, recovery=False, inherit_page_attributes=False, passed={}, errors={})
    for item in checks['passed']:
        record = json.loads((folder / (item + '.json')).read_text())
        try:
            result['passed'][item] = verify(folder, record)
        except (pikepdf.PdfError, ValueError, TypeError, RuntimeError, KeyError, IndexError) as exc:
            result['errors'][item] = str(exc)[:250]
    (folder / 'independent.json').write_text(json.dumps(result, default=str, indent=2, ensure_ascii=False))
    print('confirmed', len(result['passed']), 'held', len(result['errors']))
    if result['errors']:
        print(list(result['errors'].items())[:5])
        sys.exit(1)


if __name__ == '__main__':
    main(Path(sys.argv[1]))

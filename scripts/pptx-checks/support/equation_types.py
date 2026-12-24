# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Bind shared s: types to native OMML children, preserving their stricter a14 restrictions."""
import json
from collections import Counter
from hashlib import sha256
from zipfile import ZipFile
from lxml import etree as xml

def verify(schemas, root):
    formulas, settings = root / 'math-declarations', root / 'math-properties'
    a14='{http://schemas.microsoft.com/office/drawing/2010/main}'
    xs='{http://www.w3.org/2001/XMLSchema}'
    space='{http://www.w3.org/XML/1998/namespace}space'
    summary={}
    counts=Counter()
    read=lambda p:json.loads(p.read_text())

    def projected(bytes_,part):
        with ZipFile(bytes_) as z:
            tree=xml.fromstring(z.read(part))
        formula=tree.findall('.//'+a14+'m')[-1]
        m='{'+xml.QName(formula[0]).namespace+'}'
        values=[(''.join(n.itertext()),n.get(space)) for n in formula.iter(m+'t') if n.get(space)]
        alignment={xml.QName(n.getparent()).localname:n.get(m+'val') for n in formula.iter(m+'baseJc')}
        return dict(text=values,alignment=alignment)

    for family in 'ST':
        profile=summary[family]={'equations':[],'settings':[]}
        for edition in 'EI':
            directory=schemas/(edition+family)
            m=xml.parse(str(directory/'shared-math.xsd')).getroot()
            s=xml.parse(str(directory/'shared-commonSimpleTypes.xsd')).getroot()
            assert m.nsmap['s']==s.get('targetNamespace')
            assert m.find(xs+'complexType[@name="CT_Text"]//'+xs+'extension').get('base')=='s:ST_String'
            for key in ['XAlign','YAlign','TwipsMeasure']:
                owner=m.find(xs+'complexType[@name="CT_'+key+'"]')
                attr=owner.find(xs+'attribute[@name="val"]')
                assert attr.get('type')=='s:ST_'+key and attr.get('use')=='required'
            assert s.find(xs+'simpleType[@name="ST_TwipsMeasure"]/'+xs+'union').get('memberTypes').split()==[
                'ST_UnsignedDecimalNumber','ST_PositiveUniversalMeasure']
            assert s.find(xs+'simpleType[@name="ST_UnsignedDecimalNumber"]/'+xs+'restriction').get('base').endswith(':unsignedLong')
            enums={name:{item.get('value') for item in s.find(xs+'simpleType[@name="ST_'+name+'"]').iter(xs+'enumeration')}
                   for name in ['XAlign','YAlign']}
        probes=[p for p in read(formulas/(family+'-probes.json')) if p['id']=='OM-014']
        assert len(probes)==3 and all(not p['valid'] and not p['xsd'] for p in probes)
        assert any(p['action']=='invalid ST_YAlign' for p in probes)
        profile['badYAlign']=probes
        seen=set()
        for index in range(8):
            label=family+str(index)
            item=read(formulas/(label+'-results.json'))
            source=formulas/(label+'.pptx')
            assert sha256(source.read_bytes()).hexdigest()==item['input']
            fields=projected(source,item['source']['part'])
            assert set(fields['alignment'])=={'eqArrPr','mPr'} and len(set(fields['alignment'].values()))==1
            seen.add(fields['alignment']['eqArrPr'])
            expected={2:'',3:'  中文 & <x>  ',4:'𝛼',5:'  '}.get(index,'变量'+str(index))
            assert fields['text']==[(expected,['default','preserve'][index%2])]*2
            outputs=[]
            for entry in item['writes']:
                file=formulas/entry['name']
                assert sha256(file.read_bytes()).hexdigest()==entry['sha256']
                assert projected(file,entry['actual']['part'])==fields
                assert entry['actual']['digest']==item['source']['digest']
                outputs.append({'file':file.name,'sha256':entry['sha256'],'part':entry['actual']['part']})
                counts['equationWrites']+=1
            profile['equations'].append(dict(source=item['input'],name=label,outputs=outputs,**fields))
        assert seen==enums['YAlign']
        seen=set()
        for file in sorted(settings.glob(family+'-*.json')):
            item=read(file)
            if not item['label'].startswith(('lMargin','mcJc-')): continue
            assert not item['valid']
            if item['label'].startswith('mcJc-') and item['xsd']: seen.add(item['label'][5:])
            with ZipFile(settings/(item['name']+'.pptx')) as z:
                part=xml.fromstring(z.read(item['part']))
            key=item['label'].split('-')[0]
            node=part.find('.//{*}'+key)
            value=node.get('{'+xml.QName(node).namespace+'}val')
            for entry in item['writes']:
                path=settings/entry['filename']
                assert sha256(path.read_bytes()).hexdigest()==entry['sha256']
                with ZipFile(path) as z:
                    updated=xml.fromstring(z.read(item['part'])).find('.//{*}'+key)
                assert updated.tag==node.tag and updated.attrib==node.attrib
                assert all(report['invalidParts']==1 for report in entry['reports'])
                counts['restrictedWrites']+=1
            profile['settings'].append(dict(name=item['name'],value=value,xsd=item['xsd'],source=item['input'],
               copies=[dict(file=entry['filename'],sha256=entry['sha256']) for entry in item['writes']]))
        assert len(profile['settings'])==23 and seen==enums['XAlign']
    summary['counts']=counts
    (root/'standard-math-shared.json').write_text(json.dumps(summary,ensure_ascii=False,indent=2)+'\n')
    print(counts)

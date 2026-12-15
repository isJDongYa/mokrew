#!/usr/bin/env python3
"""Use typed XSD witnesses for real presentation.importSlides deliveries.
The controls, both editions and the reloaded target are checked here, outside
the writer. Never count byte copies without a deliberate property difference.
"""
from collections import defaultdict, Counter
from importlib.util import module_from_spec, spec_from_file_location
import re
from posixpath import dirname, basename, normpath, join
from pathlib import Path
import sys
from zipfile import ZipFile, ZIP_DEFLATED
from lxml import etree as xml

spec = spec_from_file_location('pptx_shared', Path(__file__).with_name('check-pptx-shared-declarations.py'))
shared = module_from_spec(spec)
spec.loader.exec_module(shared)
read, write, digest = shared.read, shared.write, shared.digest
gap = 'no directed write with a second reference'


def variants(witness, target, attribute):
    # Keep references and shape IDs intact. Test relationship ID changes with their owning relationship set below.
    blocked = re.compile(r'^(?:id|spid|modelId|cxnId|srcId|destId|idx|index|uri|count|rowSpan|gridSpan|hMerge|vMerge|ord)$', re.I)
    alternate = {
        'ST_FontCollectionIndex': ('major','minor'),
        'ST_StyleMatrixColumnIndex': ('1','2'),
        'ST_Index1': ('1','2'),
        'ST_AxisTypes': ('ch desOrSelf','des self'),
        'ST_ElementTypes': ('node asst','doc node'),
        'ST_Order': ('2','3'),
    }.get(witness['name'])
    if alternate and attribute:
        yield target, attribute, next(v for v in alternate if target.get(attribute)!=v)
        return
    if witness['name']=='CT_TextLanguageID':
        yield target,'val','zh-CN' if target.get('val')!='zh-CN' else 'en-US'
        return
    if witness['kind'] == 'simpleType' and ('Id' in witness['name'] or 'ID' in witness['name']):
        return
    for op, name, value, valid in witness['probes']:
        if op != 'field' or not valid or not value or value in ('-INF','INF','NaN','invalid'):
            continue
        if not name or name.startswith('{') or blocked.match(name):
            continue
        if witness['kind'] == 'simpleType':
            if name != witness['attribute'] or not attribute or attribute.startswith('{') or blocked.match(attribute):
                continue
            name = attribute
        if name in ('rot', 'spcFirstLastPara') and xml.QName(target).localname == 'bodyPr':
            continue
        if name == 'val' and re.search('Id|Count|UnsignedInt|Index|Order|AxisId', witness['name'], re.I):
            continue
        if name == 'typeface' and value not in ['Arial','Calibri','Verdana']:
            continue
        if value != target.get(name):
            yield target, name, value
    if witness['kind'] in ('simpleType', 'attribute'):
        return
    # Targets without an attribute of their own can be tested through a
    # descendant property. The final check binds its enclosing declaration.
    for child in target.iter():
        if not isinstance(child.tag, str):
            continue
        local = xml.QName(child).localname
        for name, current in child.attrib.items():
            if name in ('typeface','name','descr','title') and not current.startswith('+'):
                yield child, name, ('Verdana' if current != 'Verdana' else 'Arial') if name == 'typeface' else current + ' (2)'
            if name == 'lastClr' or name == 'val' and local == 'srgbClr':
                yield child, name, '509AC4' if current != '509AC4' else '953ACE'
            if name == 'val' and local in ('schemeClr','prstClr','sysClr'):
                choices = {'schemeClr':['accent3','accent4'], 'sysClr':['windowText','window'],'prstClr':['blue','red']}[local]
                yield child, name, next(value for value in choices if value != current)
            if name in ('w','h','x','y','cx','cy','ang','rot','sz','pos','val') and current.isdigit():
                if name=='val' and local not in ('alpha','tint','shade','satMod','lumMod','lumOff','spcPts','spcPct'):
                    continue
                yield child, name, str(max(1,int(current)+1))
            if name in ('b','i','flipV','flipH','scaled','rotWithShape','showLegendKey','showVal','showCatName','noMove','noResize'):
                yield child, name, '0' if current in ('1','true') else '1'
        if local == 'formatCode' and child.text and not len(child):
            yield child, None, '0.000' if child.text!='0.000' else '0.0'
        if local == 'v' and child.text and any(xml.QName(n).localname in ('strLit','numLit') for n in child.iterancestors()):
            if any(xml.QName(n).localname=='strLit' for n in child.iterancestors()):
                yield child, None, child.text+' 2'
            else:
                yield child, None, '1.125' if child.text!='1.125' else '2.25'
        if local == 'x' and child.text and witness['name']=='CT_Marker':
            yield child, None, '0.06' if xml.QName(target).localname=='from' else '0.94'
        if local == 't' and child.text and not len(child):
            yield child, None, child.text + ' 2'


def set_field(node, key, value):
    if key is None:
        node.text = value
    elif value is None:
        node.attrib.pop(key, None)
    else:
        node.set(key, value)


def relpath(part):
    return join(dirname(part),'_rels',basename(part)+'.rels')


def rebind(archive, changed, part, root, requested):
    """Give a real dependency another ID, in its owner and its relationship set."""
    name = relpath(part)
    if not requested or name not in archive.namelist():
        return []
    links = shared.bridge_module.read_xml(archive.read(name))
    renumbered = {}
    for link in links:
        old = link.get('Id')
        if old not in requested or link.get('Type','').endswith('/slide'):
            continue
        new = 'rVerify' + digest((part+'#'+old).encode())[:16]
        assert not any(item.get('Id')==new for item in links)
        link.set('Id',new)
        renumbered[old] = new
    if renumbered:
        changed[name] = xml.tostring(links,encoding='utf-8',xml_declaration=True)
    revised = []
    for node in root.iter():
        for attr, old in node.attrib.items():
            if old in renumbered and '/relationships}' in attr:
                node.set(attr,renumbered[old])
                revised.append((node,attr))
    return revised


def add_child(target, witness, family):
    if len(target):
        return
    drawing = ('http://purl.oclc.org/ooxml/drawingml/main' if family=='S'
               else 'http://schemas.openxmlformats.org/drawingml/2006/main')
    diagram = drawing.replace('/main','/diagram')
    chart = drawing.replace('/main','/chart')
    tags = {
        'CT_NonVisualConnectorProperties': '<a:cxnSpLocks noMove="1"/>',
        'CT_NonVisualGroupDrawingShapeProps': '<a:grpSpLocks noResize="1"/>',
        'CT_NonVisualGraphicFrameProperties': '<a:graphicFrameLocks noMove="1"/>',
        'CT_BackgroundFormatting': '<a:solidFill><a:srgbClr val="147C39"/></a:solidFill>',
        'CT_WholeE2oFormatting': '<a:ln w="25400"><a:solidFill><a:srgbClr val="621759"/></a:solidFill></a:ln>',
        'CT_StretchInfoProperties': '<a:fillRect l="2%"/>',
        'CT_EffectList': '<a:blur rad="12500"/>',
        'CT_TextListStyle': '<a:lvl1pPr algn="ctr"/>',
        'CT_Rules': '<dgm:rule type="w" val="180"/>',
        'CT_TextProps': '<a:sp3d z="12700"/>',
        'CT_ChartLines': '<c:spPr><a:ln w="19050"/></c:spPr>',
        'CT_Layout': '<c:manualLayout><c:x val="0.25"/><c:y val="0.2"/></c:manualLayout>',
    }
    if witness['name'] not in tags:
        return
    wrapper = '<root xmlns:a="'+drawing+'" xmlns:dgm="'+diagram+'" xmlns:c="'+chart+'">'+tags[witness['name']]+'</root>'
    return shared.bridge_module.read_xml(wrapper.encode())[0]


def plan(fixtures, assets, folder, schemas):
    baseline = read(folder / 'standard-shared-final.json')
    hosts = read(folder / 'hosts.json')
    sources = read(folder / 'sources.json')
    plans = folder / 'import' / 'plans'
    plans.mkdir(exist_ok=True, parents=True)
    choices = defaultdict(lambda: defaultdict(dict))
    for key, state in baseline['coverage'].items():
        if state['covered'] or {err for family in state['families'].values() for err in family['missing']} != {gap}:
            continue
        for family, status in state['families'].items():
            if not status['missing']:
                continue
            witness = baseline['records'][status['source']]['witnesses'][key]
            assert not witness['omitted'] and witness['report']['rejected']
            options = [entry for entry in hosts[key] if entry['family']==family and
                       any('/'+name+'/' in entry['part'] for name in ('slides','charts','diagrams','slideLayouts','slideMasters','theme','notesSlides'))
                       and '/notesMasters/' not in entry['part'] and '/handoutMasters/' not in entry['part']]
            # Exercise multiple independent hosts, preferring source slides
            # with compact dependency graphs where equally applicable.
            options.sort(key=lambda h: ((fixtures / sources[h['file']]['name']).stat().st_size, h['size']))
            for option in options[:3]:
                choices[option['file']][option['part']][key] = (option,witness)
    annexes = shared.Annexes(schemas)
    unique = set()
    for source in sorted(choices):
        changed = {}
        fields = []
        source_path = fixtures / sources[source]['name']
        assert digest(source_path.read_bytes()) == sources[source]['sha256']
        with ZipFile(source_path) as archive:
            for part, entries in choices[source].items():
                root = shared.bridge_module.read_xml(archive.read(part))
                if shared.bridge_module.uses_mce(root):
                    continue
                namespace = xml.QName(root).namespace
                family = next(iter(entries.values()))[0]['family']
                validators = [annexes.validator(p+family, namespace) for p in 'EI']
                if not all(v.validate(root) for v in validators):
                    continue
                requested = set()
                for key, (item,witness) in entries.items():
                    if key.startswith('RR-') or witness['name'] in ('CT_RelId','CT_RelIds','CT_ExternalData','CT_QuickTimeFile','chart','relIds'):
                        target = shared.resolve(root,item['path'])
                        requested.update(v for a,v in target.attrib.items() if '/relationships}' in a)
                used = set(rebind(archive,changed,part,root,requested))
                assert all(v.validate(root) for v in validators)
                for key, (item,witness) in sorted(entries.items(),key=lambda p:p[1][1]['kind'] != 'simpleType'):
                    target = shared.resolve(root,item['path'])
                    assert target.tag == item['tag']
                    added = add_child(target,witness,family)
                    if added is not None:
                        target.append(added)
                        if all(v.validate(root) for v in validators):
                            used.add((target,'#child'))
                        else:
                            target.remove(added)
                    for child, attr, value in variants(witness, target, item['attribute']):
                        if any((item,'#child') in used for item in (child,*child.iterancestors())):
                            break
                        if (child,attr) in used:
                            break
                        old = child.text if attr is None else child.get(attr)
                        if old == value:
                            continue
                        set_field(child,attr,value)
                        if all(v.validate(root) for v in validators):
                            used.add((child,attr))
                            break
                        set_field(child,attr,old)
                if not used:
                    continue
                original = shared.bridge_module.read_xml(archive.read(part))
                for key,(item,witness) in entries.items():
                    before = shared.resolve(original,item['path'])
                    after = shared.resolve(root,item['path'])
                    def get(n):
                        if witness['kind'] == 'simpleType':
                            return n.get(item['attribute']) if item['attribute'] else n.text
                        return shared.stable_node(n)
                    if get(before) == get(after):
                        continue
                    changes = []
                    for child,attr in sorted(used, key=lambda p: (shared.position(p[0]), str(p[1]))):
                        if after not in (child,*child.iterancestors()):
                            continue
                        route = shared.position(child)
                        raw = shared.resolve(original,route)
                        old, new = (raw.get(attr),child.get(attr)) if attr else (raw.text,child.text)
                        if attr=='#child':
                            old,new = [n.tag for n in raw],[n.tag for n in child]
                        changes.append(dict(route=route,attribute=attr,before=old,after=new))
                    assert changes
                    fields.append(dict(id=key,part=part,attribute=item['attribute'],xpath=item['xpath'],path=item['path'],changes=changes))
                    unique.add((key,family))
                changed[part] = xml.tostring(root,encoding='utf-8',xml_declaration=True)
            if fields:
                # Some fixtures deliberately split the document theme and
                # the slide master's theme. Bind the test donor master to
                # the actual theme under test. Keep the destination intact.
                binding = None
                if source in ('P225','P227','P199','P193'):
                    selected = 'ppt/theme/theme2.xml' if source=='P193' else 'ppt/theme/theme1.xml'
                    if selected in changed:
                        owner = 'ppt/slideMasters/slideMaster1.xml'
                        path = relpath(owner)
                        links = shared.bridge_module.read_xml(archive.read(path))
                        [link] = [r for r in links if r.get('Type').endswith('/theme')]
                        binding = dict(owner=owner,old=link.get('Target'),target=selected)
                        link.set('Target','/'+selected)
                        changed[path] = xml.tostring(links,encoding='utf-8',xml_declaration=True)
                donor = plans / (source+'.pptx')
                with ZipFile(donor,'w',compression=ZIP_DEFLATED) as output:
                    for info in archive.infolist():
                        output.writestr(info.filename,changed.get(info.filename,archive.read(info.filename)))
                write(plans / (source+'.json'), dict(source=source,file=sources[source],family=family,fields=fields,
                                                    donor=digest(donor.read_bytes()),binding=binding))
                print(source,len(fields),len(unique),flush=True)


def verify(fixtures, assets, folder, schemas):
    baseline = read(folder / 'standard-shared-final.json')
    assert not baseline['issues']
    index = read(assets / '规范条款与值域.json')
    plans, results = folder / 'import/plans', folder / 'import/results'
    annexes = shared.Annexes(schemas)
    stats = Counter()
    records = {}
    accepted = defaultdict(dict)
    proofs = defaultdict(list)
    for spec in sorted(plans.glob('P*.json')):
        current = read(spec)
        source = current['source']
        report = read(results / spec.name)
        assert source == report['source'] == spec.stem
        entry = records[source] = dict(input=current['file'],family=current['family'],donor=current['donor'],
                                       operation=report,fields=current['fields'],binding=current['binding'])
        if not report['writes']:
            assert report['unreachable'] and not report.get('command')
            stats['unreachable'] += 1
            continue
        assert len(report['writes']) == 2 and report['targets'] and report['imported']
        family = current['family']
        original = fixtures / current['file']['name']
        donor = plans / (source+'.pptx')
        assert digest(original.read_bytes()) == current['file']['sha256']
        assert digest(donor.read_bytes()) == current['donor']
        stats['operations'] += 1
        stats['slides'] += len(report['imported'])
        for output in report['writes']:
            file = results / output['file']
            assert digest(file.read_bytes()) == output['sha256']
            stats['files'] += 1
            output['parts'] = {}
            with ZipFile(file) as package, ZipFile(original) as control, ZipFile(donor) as altered:
                for part, target in report['targets'].items():
                    assert part != target and package.read(part) == control.read(part)
                    base = shared.bridge_module.read_xml(package.read(part))
                    source_xml = shared.bridge_module.read_xml(altered.read(part))
                    copy = shared.bridge_module.read_xml(package.read(target))
                    fields = [f for f in current['fields'] if f['part']==part]
                    identifiers = {}
                    for row in fields:
                        element = index[row['id']]
                        definition = element['model'][family]
                        identifiers[definition['tag'], '{'+definition['target']+'}'+element['name']] = row['id']
                    for name, xml_root in [(part,base),(target,copy)]:
                        checks = output['parts'][name] = {}
                        stats['parts'] += 1
                        for edition in 'EI':
                            profile = edition + family
                            validator = annexes.validator(profile,xml.QName(xml_root).namespace)
                            validator.assertValid(xml_root)
                            checks[profile] = True
                            stats[profile] += 1
                    before, incoming, final = (shared.typed_fields(root,annexes,family,identifiers)
                                               for root in (base,source_xml,copy))
                    for row in fields:
                        key = row['id']
                        anchor = (row['xpath'], row['attribute'])
                        a,b,c = before[key][anchor],incoming[key][anchor],final[key][anchor]
                        assert b == c and a != c, (source,key,row['xpath'],a,b,c)
                        if key in ('DS-090','DS-096'):
                            # These are xsd:list, not xsd:union. Also reject a
                            # single invalid token within a multi-value list.
                            node = shared.resolve(copy,row['path'])
                            attr = row['attribute']
                            valid = node.get(attr)
                            assert len(valid.split())==2
                            node.set(attr,valid+' @unknown')
                            for profile in ('E'+family,'I'+family):
                                assert not annexes.validator(profile,xml.QName(copy).namespace).validate(copy)
                            node.set(attr,valid)
                            row['badTokenRejected'] = True
                        for edit in row['changes']:
                            def read_value(xml_root):
                                n = shared.resolve(xml_root,edit['route'])
                                if edit['attribute']=='#child':
                                    return [child.tag for child in n]
                                return n.get(edit['attribute']) if edit['attribute'] else n.text
                            assert read_value(base) == edit['before'] and edit['before'] != edit['after']
                            assert read_value(source_xml) == read_value(copy) == edit['after']
                            if '/relationships}' in (edit['attribute'] or ''):
                                def link(owner, rid):
                                    links = shared.bridge_module.read_xml(package.read(relpath(owner)))
                                    [match] = [node for node in links if node.get('Id')==rid]
                                    return match.attrib
                                first, second = link(part,edit['before']),link(target,edit['after'])
                                assert first['Type']==second['Type']
                                mode = first.get('TargetMode','Internal')
                                assert mode == second.get('TargetMode','Internal')
                                if mode=='External':
                                    assert first['Target']==second['Target']
                                else:
                                    def resolved(owner,rel):
                                        return normpath(join(dirname(owner),rel['Target'])).lstrip('/')
                                    start,end = resolved(part,first),resolved(target,second)
                                    assert start in package.namelist() and end in package.namelist()
                                    assert re.sub(r'-import[0-9]+(?=\.[^/.]+$)','',end)==start
                                proof = dict(original=dict(first),copied=dict(second))
                                assert edit.setdefault('relationship',proof)==proof
                        digest_row = dict(before=a,donor=b,after=c)
                        assert row.setdefault('typed',digest_row) == digest_row
            assert set(output['parts']) == set(report['targets']) | set(report['targets'].values())
        for pos, field in enumerate(current['fields']):
            if 'typed' in field:
                proofs[field['id'],family].append([source,pos])
                stats['bindings'] += 1
            else:
                assert field['part'] in report['unreachable']
                stats['excluded'] += 1
    for key, state in baseline['coverage'].items():
        if state['covered'] or {err for family in state['families'].values() for err in family['missing']} != {gap}:
            continue
        complete = {}
        for family, current in state['families'].items():
            tested = baseline['records'][current['source']]['witnesses'][key]
            assert not tested['omitted'] and tested['report']['rejected']
            if not current['missing']:
                assert current['paths']
                complete[family] = {'prior':current['source'],'paths':current['paths']}
            elif proofs[key,family]:
                complete[family] = {'prior':current['source'],'imports':proofs[key,family]}
        if complete.keys()==state['families'].keys():
            accepted[key] = complete
    stats['new_declarations'] = len(accepted)
    write(folder / 'standard-imports.json',dict(counts=stats,accepted=accepted,records=records))
    print(stats)
    print(Counter(key.split('-')[0] for key in accepted))


if __name__ == '__main__':
    {'plan':plan,'verify':verify}[sys.argv[1]](*map(Path,sys.argv[2:6]))

#!/usr/bin/env python3
"""Bind actual extended paragraphs to shared-math.xsd. Build and review real donor files."""
from collections import Counter, defaultdict
from copy import deepcopy
from importlib.util import module_from_spec, spec_from_file_location
from pathlib import Path
import sys
from zipfile import ZipFile, ZIP_DEFLATED
from lxml import etree as xml

spec = spec_from_file_location('shared', Path(__file__).with_name('check-pptx-shared-declarations.py'))
shared = module_from_spec(spec)
spec.loader.exec_module(shared)
SLIDE = 'ppt/slides/slide1.xml'
A14 = '{http://schemas.microsoft.com/office/drawing/2010/main}'
MC = '{http://schemas.openxmlformats.org/markup-compatibility/2006}'
SPACE = '{http://www.w3.org/XML/1998/namespace}space'
SOURCES = {'S': 'P084', 'T': 'P096'}
FAMILIES = ('S', 'T')
read, write, digest = shared.read, shared.write, shared.digest
serialize = lambda item: xml.tostring(item, encoding='utf-8')


def formula(namespace, index):
    m = '{' + namespace + '}'
    def add(parent, name):
        return xml.SubElement(parent, m + name)
    def setting(parent, name, options, attribute='val'):
        node = add(parent, name)
        node.set(m + attribute, options[index % len(options)])
        return node
    def toggle(parent, names):
        for name in names.split():
            setting(parent, name, ['0', '1', 'false', 'true'])
    def argument(parent, name):
        target = add(parent, name)
        if name == 'num':
            setting(add(target, 'argPr'), 'argSz', ['-2', '-1', '0', '1', '2'])
        add(add(target, 'r'), 't').text = name + str(index)
        if name == 'den' and index % 2:
            add(target, 'ctrlPr')
    root = xml.Element(m + ('oMath' if index == 7 else 'oMathPara'), nsmap={'m': namespace})
    if index == 7:
        math = root
    else:
        setting(add(root, 'oMathParaPr'), 'jc', ['left', 'right', 'center', 'centerGroup'])
        math = add(root, 'oMath')
    for name, args in (
        ('acc', 'e'), ('bar', 'e'), ('box', 'e'), ('borderBox', 'e'), ('d', 'e e'), ('eqArr', 'e e'),
        ('f', 'num den'), ('func', 'fName e'), ('groupChr', 'e'), ('limLow', 'e lim'), ('limUpp', 'e lim'),
        ('m', ''), ('nary', 'sub sup e'), ('phant', 'e'), ('rad', 'deg e'), ('sPre', 'sub sup e'),
        ('sSub', 'e sub'), ('sSubSup', 'e sub sup'), ('sSup', 'e sup')):
        owner = add(math, name)
        pr = add(owner, name + 'Pr')
        if name in ('acc', 'groupChr'):
            setting(pr, 'chr', ['^', '¯', ''])
        if name in ('bar', 'groupChr'):
            setting(pr, 'pos', ['top', 'bot'])
        if name == 'groupChr':
            setting(pr, 'vertJc', ['bot', 'top'])
        if name == 'box':
            toggle(pr, 'opEmu noBreak diff')
            setting(pr, 'brk', ['1', '255'], 'alnAt')
            toggle(pr, 'aln')
        if name == 'borderBox':
            toggle(pr, 'hideTop hideBot hideLeft hideRight strikeH strikeV strikeBLTR strikeTLBR')
        if name == 'd':
            for key, values in [('begChr', '(['), ('sepChr', '|,'), ('endChr', ')]')]:
                setting(pr, key, values)
            toggle(pr, 'grow')
            setting(pr, 'shp', ['centered', 'match'])
        if name in ('eqArr', 'm'):
            setting(pr, 'baseJc', ['top', 'bottom', 'center', 'inline', 'inside', 'outside'])
        if name == 'eqArr':
            toggle(pr, 'maxDist objDist')
        if name == 'f':
            setting(pr, 'type', ['bar', 'skw', 'lin', 'noBar'])
        if name == 'm':
            toggle(pr, 'plcHide')
            settings = add(add(add(pr, 'mcs'), 'mc'), 'mcPr')
            setting(settings, 'count', ['1', '2'])
            row = add(owner, 'mr')
            for _ in range(1 + index % 2):
                argument(row, 'e')
        if name == 'nary':
            setting(pr, 'chr', '∫∑')
            setting(pr, 'limLoc', ['undOvr', 'subSup'])
            toggle(pr, 'grow subHide supHide')
        if name == 'phant':
            toggle(pr, 'show zeroWid zeroAsc zeroDesc transp')
        if name == 'rad':
            toggle(pr, 'degHide')
        if name == 'sSubSup':
            toggle(pr, 'alnScr')
        if index % 2:
            add(pr, 'ctrlPr')
        for arg in args.split():
            argument(owner, arg)
    for literal in (False, True):
        run = add(math, 'r')
        style = add(run, 'rPr')
        toggle(style, 'lit')
        if literal:
            toggle(style, 'nor')
        else:
            setting(style, 'scr', ['roman', 'script', 'fraktur', 'double-struck', 'sans-serif', 'monospace'])
            setting(style, 'sty', ['p', 'b', 'i', 'bi'])
        setting(style, 'brk', ['1', '255'], 'alnAt')
        toggle(style, 'aln')
        text = add(run, 't')
        text.set(SPACE, ['default', 'preserve'][index % 2])
        text.text = {2: '', 3: '  中文 & <x>  ', 4: '𝛼', 5: '  '}.get(index, '变量' + str(index))
    return root


def normalize(element):
    return [element.tag, sorted(element.attrib.items()), element.text or '', list(map(normalize, element))]


def bindings(root, schema, declarations):
    namespace = xml.QName(root).namespace
    ids = {(v['model']['S']['tag'], v['name']): k for k, v in declarations.items()}
    records = defaultdict(list)
    def bind(node, active, kind, name, attr):
        if not name or xml.QName(name).namespace != namespace:
            return
        key = ids[kind, xml.QName(name).localname]
        records[key].append((node, attr))
    errors = shared.walk_typed(schema, root, bind)
    assert not errors, [str(e)[:320] for e in errors[:2]]
    # Group references are not entered by element_hook. Check actual model
    # references and actual, ordered group members on their owning elements.
    target = '{' + namespace + '}'
    math = root if root.tag == target + 'oMath' else root.find(target + 'oMath')
    choices = [particle.local_name for particle in schema.groups['EG_OMathMathElements'].iter_elements()]
    assert [xml.QName(n).localname for n in math] == choices + ['r']
    assert schema.types['CT_OMath'].content[0].ref is schema.groups['EG_OMathElements']
    assert schema.groups['EG_OMathElements'][0].ref is schema.groups['EG_OMathMathElements']
    records['OM-075'].append((math, None))
    records['OM-076'].append((math, None))
    style = math.find(target + 'r/' + target + 'rPr')
    assert [k.local_name for k in schema.groups['EG_ScriptStyle'].iter_elements()] == ['scr', 'sty']
    assert [xml.QName(n).localname for n in style][1:3] == ['scr', 'sty']
    records['OM-028'].append((style, None))
    return records


def cases(root, records, annexes, family, out):
    namespace = xml.QName(root).namespace
    m = '{' + namespace + '}'
    validators = [annexes.validator(e + family, namespace) for e in 'EI']
    for key, items in sorted(records.items()):
        node, attribute = items[0]
        if key == 'OM-030':
            node, attribute = next(item for item in items if SPACE in item[0].attrib)
        if key == 'OM-031':
            node, attribute = next(item for item in items if item[0].find(m + 'rPr') is not None)
        path = shared.position(node)
        def probe(name, edit, extension=None):
            trial = deepcopy(root)
            edit(shared.resolve(trial, path))
            xml_bytes = serialize(trial)
            assert xml_bytes != serialize(root), (name, key)
            accepted = [schema.validate(trial) for schema in validators]
            assert accepted[0] == accepted[1]
            valid = accepted[0] if extension is None else extension
            field = '.'.join(map(str, path))
            out.append(dict(id=key, address=field, action=name, xsd=accepted[0], valid=valid,
                            sha256=digest(xml_bytes), xml=xml_bytes.decode()))
        if attribute:
            values = {'OM-001': ['0','1','255','256'], 'OM-003': ['-3','-2','2','3'], 'OM-009': ['', 'α', 'xy']}.get(key, ['bad-value'])
            for value in values:
                if value != node.get(attribute):
                    probe('attribute '+value, lambda n: n.set(attribute, value))
        else:
            probe('misplaced element', lambda n: xml.SubElement(n, m + 'argSz' if n.tag != m + 'argPr' else m + 'jc'))
            if key == 'OM-014':
                probe('invalid ST_YAlign', lambda n: n.set(m + 'val', 'middle'))
            for name in node.attrib:
                probe('omit @' + xml.QName(name).localname, lambda n: n.attrib.pop(name))
                if name == SPACE:
                    probe('bad xml:space', lambda n: n.set(SPACE, 'unknown'))
            for i, child in enumerate(node):
                label = xml.QName(child).localname
                probe('omit '+label, lambda n: n.remove(n[i]), False if node.tag == m + 'r' and label == 't' else None)
                probe('repeat '+label, lambda n: n.insert(i, deepcopy(n[i])))
            if len(node) > 1 and serialize(node[0]) != serialize(node[-1]):
                probe('wrong order', lambda n: n.insert(0, n[-1]))
        if key in ['OM-091', 'OM-092']:
            probe('wrong root namespace', lambda n: setattr(n, 'tag', '{urn:wrong}' + xml.QName(n).localname))
            probe('document settings in paragraph', lambda n: (n.clear(), setattr(n, 'tag', m + 'mathPr')), False)
        if key in ['OM-043','OM-055','OM-058']:
            restricted = {'OM-043':['rSpRule','rSp'], 'OM-055':['mcJc'], 'OM-058':['rSpRule','cGpRule','rSp','cSp','cGp']}[key]
            for name in restricted:
                def prohibited(n):
                    child = xml.Element(m + name, {m + 'val': 'left' if name=='mcJc' else '1'})
                    n.insert(next((i for i, value in enumerate(n) if value.tag in (m + 'ctrlPr', m + 'mcs')), len(n)), child)
                probe('disallowed '+name, prohibited, False)


def prepare(assets, schemas, seeds, output):
    declarations = {k:v for k,v in read(assets / '规范条款与值域.json').items() if k.startswith('OM-')}
    assert len(declarations)==92
    annexes = shared.Annexes(schemas)
    output.mkdir(parents=True, exist_ok=True)
    for family in FAMILIES:
        source = SOURCES[family] + '-full.pptx'
        items, mutations = [], []
        with ZipFile(seeds / source) as archive:
            template = xml.fromstring(archive.read(SLIDE))
            paragraph = template.findall('.//' + A14 + 'm')[-1]
            assert paragraph[0].tag.endswith('}oMath')
            ns = xml.QName(paragraph[0]).namespace
            assert ns == declarations['OM-001']['model'][family]['target']
            for index in range(8):
                label = family + str(index)
                root = formula(ns, index)
                types = bindings(root, annexes.model('E' + family, ns), declarations)
                assert set(types) == set(bindings(root, annexes.model('I' + family, ns), declarations))
                if index==1:
                    cases(root, types, annexes, family, mutations)
                if index==7:
                    cases(root, {'OM-092': types['OM-092']}, annexes, family, mutations)
                paragraph.replace(paragraph[0], root)
                fallback = template.findall('.//' + MC + 'Fallback')[-1]
                next(fallback.iterfind('.//{*}t')).text = 'Equation ' + label
                path = output / (label + '.pptx')
                with ZipFile(path, 'w', compression=ZIP_DEFLATED) as writer:
                    for name in archive.namelist():
                        writer.writestr(name, serialize(template) if name==SLIDE else archive.read(name))
                items.append(dict(label=label, digest=digest(path.read_bytes()), ast=normalize(root), declarations=sorted(types)))
        print(family, len(set(row['id'] for row in mutations)), len(mutations), Counter(row['valid'] for row in mutations))
        write(output / (family + '.json'), dict(source=source, seed=digest((seeds / source).read_bytes()),
            family=family, items=items, probes=mutations))


def data_digest(value):
    import json
    return digest(json.dumps(value, ensure_ascii=False, separators=(',', ':')).encode('utf-8'))


def inspect_file(path, part, expected, family, annexes, counts):
    with ZipFile(path) as archive:
        host = xml.fromstring(archive.read(part), xml.XMLParser(resolve_entities=False, no_network=True))
    checks = host.findall('.//' + A14 + 'm')
    formula = checks[-1][0]
    namespace = xml.QName(formula).namespace
    assert data_digest(normalize(formula)) == expected, path
    for alt in list(host.iter(MC + 'AlternateContent')):
        fallback = alt.find(MC + 'Fallback')
        assert len(fallback) == 1
        alt.getparent().replace(alt, fallback[0])
    for edition in 'EI':
        profile = edition + family
        annexes.validator(profile, xml.QName(host).namespace).assertValid(host)
        annexes.validator(profile, namespace).assertValid(formula)
        counts['hostChecks'] += 1
        counts['formulaChecks'] += 1
    return deepcopy(formula)


def verify(assets, schemas, seeds, output):
    declarations = {k:v for k,v in read(assets / '规范条款与值域.json').items() if k.startswith('OM-')}
    annexes = shared.Annexes(schemas)
    counts = Counter()
    summaries = defaultdict(dict)
    results = {}
    for family in FAMILIES:
        plan = read(output / (family + '.json'))
        assert digest((seeds / plan['source']).read_bytes()) == plan['seed']
        observed = read(output / (family + '-probes.json'))
        assert len(plan['probes']) == len(observed)
        probes = defaultdict(list)
        for expected, row in zip(plan['probes'], observed):
            assert digest(expected.pop('xml').encode()) == row['sha256']
            assert expected == {k:v for k,v in row.items() if k != 'results'}
            for report in row['results']:
                assert report['valid'] == expected['valid']
                if not report['valid']:
                    assert report['issues'] and all('/a14:m' in i['xpath'] for i in report['issues'])
            probes[row['id']].append(row)
            counts['acceptedProbes' if row['valid'] else 'rejectedProbes'] += 1
        instances = defaultdict(list)
        records = []
        for item in plan['items']:
            record = read(output / (item['label'] + '-results.json'))
            seed = output / (item['label'] + '.pptx')
            assert digest(seed.read_bytes()) == record['input'] == item['digest']
            assert data_digest(item['ast']) == record['source']['digest']
            original = inspect_file(seed, SLIDE, record['source']['digest'], family, annexes, counts)
            counts['inputs'] += 1
            counts['astElements'] += record['source']['nodes']
            counts['agentAttributes'] += record['source']['fields']
            nspace = xml.QName(original).namespace
            typed = bindings(original, annexes.model('E' + family, nspace), declarations)
            assert sorted(typed) == item['declarations']
            latest = bindings(original, annexes.model('I' + family, nspace), declarations)
            assert sorted(typed) == sorted(latest)
            for key, fields in typed.items():
                def signature(entries):
                    return [(shared.position(node), attr, node.get(attr) if attr else data_digest(normalize(node))) for node, attr in entries]
                signature_old = signature(fields)
                assert signature_old == signature(latest[key])
                instances[key].append(dict(label=item['label'], count=len(fields), sha256=data_digest(signature_old),
                                    example=signature_old[0], values=sorted({n.get(attr) for n, attr in fields if attr})))
            assert len(record['writes']) == (2 if item['label'].endswith('0') else 4)
            for entry in record['writes']:
                file = output / entry['name']
                assert digest(file.read_bytes()) == entry['sha256']
                part = entry['actual']['part']
                counts['outputs'] += 1
                saved = inspect_file(file, part, record['source']['digest'], family, annexes, counts)
                assert normalize(saved) == normalize(original)
                if entry['position']:
                    assert part != SLIDE
                    with ZipFile(file) as saved_file, ZipFile(output/(family+'0.pptx')) as start:
                        assert saved_file.read(SLIDE) == start.read(SLIDE)
                    assert record['source']['digest'] != records[0]['source']['digest']
                    counts['imports'] += 1
                else:
                    assert part == SLIDE
                    counts['adjacentEdits'] += 1
            records.append(record)
        for identifier, cases in sorted(instances.items()):
            spec = declarations[identifier]
            tests = probes[identifier]
            assert tests and any(not probe['valid'] for probe in tests)
            values = sorted({v for row in cases for v in row['values']})
            if spec['model'][family]['tag']=='simpleType':
                for e in 'EI':
                    scheme = annexes.model(e+family, spec['model'][family]['target'])
                    required = set(scheme.types[spec['name']].enumeration or [])
                    assert required <= set(values), (identifier, required, values)
            assert any(row['label'] != family+'0' for row in cases)
            # A previously absent property is a concrete structural change.
            # For present properties compare actual content and values as
            # well as the binding locations to exclude coincidental matches.
            baseline = next((row for row in cases if row['label']==family+'0'),None)
            changed = [row['label'] for row in cases if baseline is None or row['example'][2] != baseline['example'][2]]
            assert changed, identifier
            summaries[identifier][family] = dict(name=spec['name'], witnesses=cases, changes=changed, values=values,
                positive=sum(t['valid'] for t in tests), negative=sum(not t['valid'] for t in tests))
        results[family] = dict(seed=plan['seed'], cases=records, probes=observed)
    accepted = sorted(k for k, profiles in summaries.items() if set(profiles)==set(FAMILIES))
    print('OM',len(accepted),counts)
    write(output / 'standard-omml.json',dict(counts=counts, accepted=accepted, declarations=summaries, results=results))


if __name__ == '__main__':
    {'plan':prepare,'verify':verify}[sys.argv[1]](*map(Path, sys.argv[2:]))

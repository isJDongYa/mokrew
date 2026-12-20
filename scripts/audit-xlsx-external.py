"""Validate the real External round trip independently from the XLSX engine.
Generate evidence with --write. Release mode never updates any baseline.
"""
from collections import Counter
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile
from hashlib import sha256
import csv, json, re, sys, os, math, subprocess

def check(truth, reason):
    if not truth:
        raise ValueError(reason)

def digest(path):
    return sha256(path.read_bytes()).hexdigest()

def load(path):
    return json.loads(path.read_bytes())

def dump(data):
    return json.dumps(data,ensure_ascii=True,separators=(',',':'),sort_keys=True)

def extract(path):
    ns='{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
    with ZipFile(path) as z:
        check(len(z.namelist())==len(set(z.namelist())) and z.testzip() is None,'invalid ZIP')
        root=ET.fromstring(z.read('xl/worksheets/sheet1.xml'))
        strings=[]
        if 'xl/sharedStrings.xml' in z.namelist():
            for item in ET.fromstring(z.read('xl/sharedStrings.xml')):
                strings.append(''.join(t.text or '' for t in item.iter(ns+'t')))
        cells={}
        for c in root.iter(ns+'c'):
            k=c.get('r')
            check(k and k not in cells,'duplicate address')
            typ=c.get('t','n')
            f=c.find(ns+'f')
            raw=c.findtext(ns+'v')
            v=raw
            if typ=='inlineStr':v=''.join(t.text or '' for t in c.iter(ns+'t'))
            if raw not in [None,'']:
                if typ=='n':v=float(raw)
                if typ=='s':v=strings[int(raw)]
                if typ=='b':v=raw=='1'
            if typ in ('s','str','inlineStr') and v is not None:
                v=re.sub(r'_x([0-9a-fA-F]{4})_',lambda m:chr(int(m[1],16)),v)
            cells[k]={'f':None if f is None else f.text,'attrs':{} if f is None else f.attrib,
                      'type':typ,'raw':raw,'value':v}
    return cells

# Verify lexical structure as well as the cache. Quoted strings are opaque.
# This profile adds function/parameter prefixes and rounds literals to 15
# significant digits. No other token changes are automatically accepted.
def same_expression(left,right):
    if left==right:return True
    parts=r'("(?:[^"]|"")*")'
    def tokens(text):
        for i,part in enumerate(re.split(parts,text)):
            if i%2:
                yield part
                continue
            raw=re.sub(r'(?<![\w.])_(?:xlfn|xlpm|xleta)\.(?=[A-Za-z_])','',part)
            for k,chunk in enumerate(re.split(r'(?<![\w.$])(\d+\.\d+|\.\d+)(?![\w.])',raw)):
                yield float(chunk) if k%2 else chunk
    a,b=list(tokens(left)),list(tokens(right))
    return len(a)==len(b) and all(x==y or isinstance(x,float) and isinstance(y,float) and
        x!=0 and y!=0 and math.isfinite(x) and math.isfinite(y) and math.isclose(x,y,rel_tol=1e-14,abs_tol=0)
        for x,y in zip(a,b))

def compare(original, observed, local):
    if not observed.get('f'):
        return 'text' if observed.get('type') in ('s','str','inlineStr') else 'lost'
    if not same_expression(original['f'],observed['f']):
        return 'constant' if re.fullmatch(r'[\d+\-*/%^(). eE]+|"(?:[^"]|"")*"|(?:TRUE|FALSE)(?:\(\))?',observed['f']) else 'formula'
    for field in ['t','ref','si']:
        if original.get('attrs',{}).get(field)!=observed.get('attrs',{}).get(field):return 'group'
    kind={'e':'error','n':'number','s':'formulaString','str':'formulaString','inlineStr':'formulaString','b':'boolean'}.get(observed.get('type'))
    if kind!=local['kind']:return 'type'
    a,b=local.get('value'),observed.get('value')
    if kind=='number':
        if type(b) not in (float,int) or not math.isfinite(b):return 'number'
        if a==b:return 'exact'
        # Tiny nonzero tails never pass by absolute tolerance, including zero.
        if a!=0 and b!=0 and math.isclose(a,b,rel_tol=1e-12,abs_tol=0):return 'precision'
        return 'number'
    return 'exact' if type(a)==type(b) and a==b else 'value'

def controls():
    original={'f':'SUM(A1:A2)','attrs':{}}
    local={'kind':'number','value':0}
    for issue,delta in [
        ('lost',{'f':None}),('constant',{'f':'0'}),('text',{'f':None,'type':'str','value':'=SUM(A1:A2)'}),
        ('constant',{'f':'(0E+2)'}),('constant',{'f':'"0"'}),('constant',{'f':'FALSE()'}),
        ('formula',{'f':'IF(A1=0,0,0)'}),('formula',{'f':'SUM(A1:A3)'}),
        ('type',{'type':'str','value':'0'}),('type',{'type':'b','value':False}),
        ('number',{'value':1e-25}),('group',{'attrs':{'t':'array','ref':'B1:B2'}})
    ]:
        check(compare(original,{**original,'value':0,'type':'n',**delta},local)==issue,issue)
    check(compare({**original,'attrs':{'t':'array','ref':'B1:C2'}},
        {**original,'attrs':{'t':'array','ref':'B1:C1'}},local)=='group','shrinking array')
    check(compare(original,{**original,'type':'e','value':'#N/A'},{'kind':'formulaString','value':'#N/A'})=='type','error vs text')

def table(path,rows):
    with path.open('w',encoding='utf-8-sig',newline='',errors='backslashreplace') as f:
        csv.writer(f,delimiter='\t',lineterminator='\n').writerows(rows)

def evaluate(folder,write=False):
    folder=Path(folder)
    samples=folder/'最终兼容'
    info=load(samples/'交互复算.json')
    local=load(folder/'input-paths.json')
    paths={'original':samples/'K3-普通导出.xlsx','copy':samples/'K3-兼容导出.xlsx','native':samples/'K3-native-recalc.xlsx',
           'entryInput':folder/'K3-entry-source.xlsx','entryNative':folder/'K3-entry.xlsx'}
    hashes={key:digest(path) for key,path in paths.items()}
    for tag in ['original','copy','native']:
        check(info[tag]==hashes[tag],'document hash mismatch '+tag)
    profile=info['report']['profile']
    check(profile=='spreadsheet-compatibility-v1','wrong External profile')
    old,source,native,untouched,entry=[extract(path) for path in paths.values()]
    check(source['A1']['value']==untouched['A1']['value']==0 and native['A1']['value']==entry['A1']['value']==1,'sentinel')
    check(len(info['meta'])==len({x['name'] for x in info['meta']})==len(local['test'])==72,'missing function')
    expected=[c+str(n) for n in range(12,84) for c in 'CDEFGHIJ']+[k for k,_ in info['extra']]
    check(len(set(expected))==len(expected)==616,'position count')
    for slot in ['originalResults','copyResults','nativeRead','nativeRecalculated']:
        check([x['address'] for x in info[slot]]==expected,'missing or moved position '+slot)
    rewrites={item['cell'] for item in info['report']['rewritten']}
    check(len(rewrites)==len(info['report']['rewritten']) and rewrites.issubset(set(expected)),'bad rewrite list')
    report={}
    grid=[['地址','名称','转换','原式','输出公式','输出属性','原值类型','本地值','执行状态','WPS保存公式','WPS属性','缓存类型','原始v','解码值','公式拼写','判定','重开重算值']]
    for i,key in enumerate(expected):
        name=info['meta'][i//8]['name'] if i<576 else 'control'
        start=old[key]
        before=source[key]
        after=native.get(key,{})
        candidate=info['copyResults'][i]
        trace=info['copyTraces'][i]
        check(trace['cell']==key and before['f'] and start['f'],'missing input '+key)
        check(candidate.get('formula')==before['f'],'cached formula mismatch '+key)
        if key in rewrites:check(trace['execution']=='evaluated','not recalculated '+key)
        check((start['f']!=before['f'])==(key in rewrites),'unexpected edit '+key)
        result=compare(before,after,candidate)
        check(result not in {'lost','text','constant','group','formula'},'formula loss '+key)
        if key in rewrites:
            check(result in ('exact','precision'),'unsafe conversion '+key+' '+result)
        change=before['f']!=after['f']
        report[key]={'name':name,'rewritten':key in rewrites,'result':result,'formula':after.get('f'),
            'attributes':after['attrs'],'type':after['type'],'value':after['value'],'source':trace['execution'],'renamed':change}
        grid.append([key,name,int(key in rewrites),start['f'],before['f'],dump(before['attrs']),candidate['kind'],
            dump(candidate['value']),trace['execution'],after['f'],dump(after['attrs']),after['type'],dump(after['raw']),
            dump(after['value']),int(change),result,dump(info['nativeRecalculated'][i]['value'])])
    pathsTable=[['名称','单格地址','提交公式','单格保存公式','t','v','同式文件地址','文件保存公式','t','v','IF兼容副本','判定','差异说明']]
    individual={}
    for i,row in enumerate(info['meta']):
        k='A'+str(i+2)
        pos,expr=local['test'][i]
        check(row['index']==i+12 and pos=='T'+str(i+2) and expr==row['paste'][0],'input mismatch')
        a,b=entry.get(k,{}),entry.get(pos,{})
        check(not untouched.get(k,{}).get('f') and untouched[pos]['f'],'invalid input table')
        refused=row['name'] in ('RANK.AVG','RANK.EQ')
        check(bool(a.get('f'))==bool(b.get('f'))== (not refused),'unexpected entry loss '+k)
        main='C'+str(i+12)
        individual[row['name']]={'entry':a,'file':b,'address':k,'refused':refused,'main':report[main]['result']}
        pathsTable.append([row['name'],k,expr,a.get('f'),a.get('type'),dump(a.get('value')),pos,b.get('f'),b.get('type'),
            dump(b.get('value')),main,report[main]['result'],'编辑框提示函数参数错，取消输入。文件保存后缺式' if refused else
            ('两种拼写或结果不同' if a.get('f')!=b.get('f') or a.get('value')!=b.get('value') else '相同')])
    check(len(individual)==72,'entry count')
    summary={'version':3,'profile':profile,'hashes':hashes,'cells':report,'typed':individual,
       'counts':dict(Counter(row['main'] for row in individual.values())),'replacements':len(rewrites)}
    if write:
        table(folder/'WPS逐格.tsv',grid)
        table(folder/'输入路径.tsv',pathsTable)
        (folder/'WPS证据.json').write_text(dump(summary)+'\n')
        (folder/'数组和类型对照.json').write_text(dump({k:v for k,v in entry.items() if k[0] in 'VWXYZ'})+'\n')
    else:check(summary==load(folder/'WPS证据.json'),'frozen evidence has changed')
    return summary

def field_bindings(path):
    # This audit is specific to External's workbook relationships and 1-based vm.
    # Follow both indirections. Never infer an error based on a cell's name,
    # the formula source or an unbound record in a rich value part.
    import posixpath
    m='{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
    rd='{http://schemas.microsoft.com/office/spreadsheetml/2017/richdata}'
    rel='{http://schemas.openxmlformats.org/package/2006/relationships}'
    with ZipFile(path) as z:
        rels=ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))
        def related(kind):
            prefix='http://schemas.openxmlformats.org/officeDocument/2006/relationships/' if kind=='sheetMetadata' else 'http://schemas.microsoft.com/office/2017/06/relationships/'
            targets=[r.get('Target') for r in rels.findall(rel+'Relationship')
                if r.get('Type')==prefix+kind and r.get('TargetMode','Internal')=='Internal']
            check(len(targets)==1,'missing or ambiguous '+kind)
            part=posixpath.normpath(posixpath.join('xl',targets[0])).lstrip('/')
            return ET.fromstring(z.read(part))
        sheet=ET.fromstring(z.read('xl/worksheets/sheet1.xml'))
        meta=related('sheetMetadata')
        types=meta.findall(m+'metadataTypes/'+m+'metadataType')
        blocks=meta.findall(m+'valueMetadata/'+m+'bk')
        future=meta.findall(m+"futureMetadata[@name='XLRICHVALUE']/"+m+'bk')
        values=related('rdRichValue').findall(rd+'rv')
        structures=related('rdRichValueStructure').findall(rd+'s')
    def at(items,index,base=0):
        n=int(index)-base
        check(0<=n<len(items),'metadata index out of bounds')
        return items[n]
    result={}
    for c in sheet.findall(m+'sheetData/'+m+'row/'+m+'c'):
        vm=c.get('vm')
        if not vm or c.get('t')!='e' or c.findtext(m+'v')!='#VALUE!':continue
        records=[r for r in at(blocks,vm,1).findall(m+'rc') if at(types,r.get('t'),1).get('name')=='XLRICHVALUE']
        if not records:continue
        check(len(records)==1,'ambiguous rich value')
        bindings=at(future,records[0].get('v')).findall(m+'extLst/'+m+'ext/'+rd+'rvb')
        check(len(bindings)==1,'ambiguous binding')
        index=bindings[0].get('i')
        value=at(values,index)
        structure=at(structures,value.get('s'))
        if structure.get('t')!='_error':continue
        keys=structure.findall(rd+'k')
        data=value.findall(rd+'v')
        check(len(keys)==len(data)==len({k.get('n') for k in keys}),'invalid error structure')
        entries={k.get('n'):(k.get('t'),v.text) for k,v in zip(keys,data)}
        if entries.get('errorType')!=('i','12'):continue
        propagated=entries.get('propagated') in [('b','1'),('b','true')]
        if not propagated and entries.get('field',(None,))[0]!='s':continue
        result[c.get('r')]={'vm':int(vm),'record':int(index),'errorType':12,'propagated':propagated,
                            'cache':'#VALUE!','decoded':'#FIELD!'}
    return result

def semantic_results(folder,result):
    samples=folder/'最终兼容'
    rows=load(samples/'交互复算.json')
    native=field_bindings(samples/'K3-native-recalc.xlsx')
    counts,main=Counter(),Counter()
    for local,opened in zip(rows['copyResults'],rows['nativeRead']):
        k=local['address']
        raw=result['cells'][k]
        status=raw['result']
        if k in native:
            check(raw['type']=='e' and raw['value']==native[k]['cache'],'wrong cache '+k)
            check(opened['kind']=='error' and opened['value']==native[k]['decoded'],'unread extended error '+k)
            if status=='value' and local['kind']=='error' and local['value']==native[k]['decoded']:
                status='same-extended-error'
        counts[status]+=1
        if k.startswith('C'):main[status]+=1
    return {'bindings':native,'counts':dict(counts),'main':dict(main),'legacyMain':result['counts']}

def fingerprint(obj):
    return sha256(dump(obj).encode()).hexdigest()

def differences(current,baseline):
    check(baseline['version']==current['version']==3 and baseline['profile']==current['profile'],'incompatible baseline')
    check(set(current['cells'])==set(baseline['cells']) and set(current['typed'])==set(baseline['typed']),'incomplete reference')
    check(all(current['hashes'][k]==baseline['hashes'][k] for k in ['original','entryInput']),'different test input')
    for name,row in current['typed'].items():
        check(row['address']==baseline['typed'][name]['address'],'moved input '+name)
    ok={'exact','precision'}
    for k,v in current['cells'].items():
        old=baseline['cells'][k]
        check(old['name']==v['name'],'moved formula '+k)
        if v['result'] not in ok and old['result'] in ok:status='new-difference'
        elif v['result'] in ok and old['result'] not in ok:status='resolved'
        elif v['result'] not in ok:status='known-difference'
        else:status='consistent'
        changed=[key for key in ['type','attributes','formula','source'] if old[key]!=v[key]]
        yield k,status,changed

def provenance(capture):
    def git(*args):
        return subprocess.check_output(['git',*args],text=True).strip()
    check(not git('status','--porcelain','--untracked-files=normal'),'build requires clean source')
    base=Path(os.environ.get('MOKREW_DOCUMENT_TREE', 'dist/tree'))/'node_modules/@mokrew'
    packages=['document','growth.document.xlsx','growth.documents','contracts']
    build={}
    for package in packages:
        files=sorted((base/package/'dist').rglob('*.js'))
        check(files,'missing build '+package)
        build.update({str(p):digest(p) for p in files})
    return {'version':1,'commit':git('rev-parse','HEAD'),'sourceTree':git('rev-parse','HEAD^{tree}'),
            'profile':capture['profile'],'node':subprocess.check_output(['node','-v'],text=True).strip(),
            'capture':fingerprint(capture),'files':build}

def review(current,baseline,approval,identity=None):
    delta=list(differences(current,baseline))
    def present(x):
        return isinstance(x,str) and x.strip() not in ('','待独立复审','pending','-')
    check(present(approval.get('reviewer')) and approval.get('approved') is True and
          approval.get('capture')==fingerprint(current) and approval.get('baseline')==fingerprint(baseline)
          and identity and approval.get('build')==fingerprint(identity),'missing independent review')
    decisions=approval.get('decisions')
    check(isinstance(decisions,dict),'missing decisions')
    for k,status,changed in delta:
        if status!='consistent' or changed:
            d=decisions.get(k)
            check(isinstance(d,dict) and all(present(d.get(key)) for key in ('decision','owner','reason','retest','reviewer'))
                  and d['reviewer']==approval['reviewer'] and d.get('status')==status,'missing discrepancy review '+k)
    return dict(Counter(status for _,status,_ in delta))

if __name__=='__main__':
    controls()
    release='--release' in sys.argv
    folder=Path(sys.argv[1])
    write='--write' in sys.argv
    check(not (release and (write or '--candidate' in sys.argv)),'release is read-only')
    result=evaluate(folder,write)
    for bad in [{**result,'version':2},{**result,'cells':{}},{**result,'profile':'other'},
                {**result,'hashes':{**result['hashes'],'original':'other'}}]:
        try:list(differences(result,bad))
        except ValueError:pass
        else:raise ValueError('gate accepted incomplete input')
    try:review(result,result,{})
    except ValueError:pass
    else:raise ValueError('gate accepted missing approval')
    print('External',len(result['typed']),'positions',len(result['cells']),'changes',result['replacements'],result['counts'])
    print('negative controls OK')
    identity_path=folder/'构建身份.json'
    if '--candidate' in sys.argv:
        baseline=load(Path(sys.argv[sys.argv.index('--candidate')+1]))
        delta=list(differences(result,baseline))
        identity=provenance(result)
        semantic=semantic_results(folder,result)
        # This dossier is evidence only. Never populate an approval or change
        # the reviewed baseline, even if the latest result happens to match.
        dossier={'capture':fingerprint(result),'baseline':fingerprint(baseline),'build':fingerprint(identity),
                 'counts':dict(Counter(status for _,status,_ in delta)),
                 'rows':{k:{'status':status,'changed':changes} for k,status,changes in delta}}
        for path,obj in [(identity_path,identity),(folder/'候选差异.json',dossier),(folder/'扩展错误.json',semantic)]:
            if write:
                check(not path.exists() or load(path)==obj,'refuse to replace frozen candidate')
                if not path.exists():
                    with path.open('x') as out:out.write(dump(obj)+'\n')
            else:check(load(path)==obj,'candidate has changed')
        print('Unapproved candidate',dossier['counts'],'semantic',semantic['main'])
    if release:
        check(os.environ.get('XLSX_K3_REVIEWED_BASELINE') and os.environ.get('XLSX_K3_REVIEW'),
              'Release blocked: missing independently reviewed baseline or review')
        check(semantic_results(folder,result)==load(folder/'扩展错误.json'),'semantic results differ')
        identity=load(identity_path)
        check(identity==provenance(result),'reviewed build differs')
        print(review(result,load(Path(os.environ['XLSX_K3_REVIEWED_BASELINE'])),load(Path(os.environ['XLSX_K3_REVIEW'])),identity))

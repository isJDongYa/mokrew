"""Validate the real WPS round trip independently from the XLSX engine.
Generate evidence with --write. Release mode never updates any baseline.
"""
from collections import Counter
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile
from hashlib import sha256
import csv, json, re, sys, os, math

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

def compare(original, observed, local):
    if not observed.get('f'):
        return 'text' if observed.get('type') in ('s','str','inlineStr') else 'lost'
    if not re.search('[a-zA-Z(]',observed['f']) and original.get('f')!=observed['f']:
        return 'constant'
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
    check(profile=='macOS-12.1.29182-zh-CN','wrong WPS profile')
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
        check((start['f']!=before['f'])==(key in rewrites),'unexpected edit '+key)
        result=compare(before,after,candidate)
        check(result not in {'lost','text','constant','group'},'formula loss '+key)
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

def review(current,baseline,approval):
    check(baseline['version']==current['version']==3 and baseline['profile']==current['profile'],'incompatible baseline')
    check(set(current['cells'])==set(baseline['cells']) and set(current['typed'])==set(baseline['typed']),'incomplete reference')
    check(approval.get('reviewer') and approval.get('approved') is True and
          approval.get('capture')==sha256(dump(current).encode()).hexdigest() and
          approval.get('baseline')==sha256(dump(baseline).encode()).hexdigest(),'missing independent review')
    diff=Counter()
    ok={'exact','precision'}
    for k,v in current['cells'].items():
        old=baseline['cells'][k]
        if v['result'] not in ok and old['result'] in ok:status='new-difference'
        elif v['result'] in ok and old['result'] not in ok:status='resolved'
        elif v['result'] not in ok:status='known-difference'
        else:status='consistent'
        if status in ('new-difference','known-difference') or v['type']!=old['type'] or v['attributes']!=old['attributes']:
            check(approval.get('decisions',{}).get(k),'missing discrepancy review '+k)
        diff[status]+=1
    return dict(diff)

if __name__=='__main__':
    controls()
    release='--release' in sys.argv
    check(not (release and '--write' in sys.argv),'release is read-only')
    result=evaluate(Path(sys.argv[1]),'--write' in sys.argv)
    for bad in [{**result,'version':2},{**result,'cells':{}},{**result,'profile':'other'},result]:
        try:review(result,bad,{})
        except ValueError:pass
        else:raise ValueError('gate accepted incomplete input')
    print('WPS',len(result['typed']),'positions',len(result['cells']),'changes',result['replacements'],result['counts'])
    print('negative controls OK')
    if release:
        check(os.environ.get('XLSX_K3_REVIEWED_BASELINE') and os.environ.get('XLSX_K3_REVIEW'),
              'Release blocked: missing independently reviewed baseline or review')
        print(review(result,load(Path(os.environ['XLSX_K3_REVIEWED_BASELINE'])),load(Path(os.environ['XLSX_K3_REVIEW']))))

"""Publish measured denominators, including failing cases, for a single build."""
import hashlib, json, math, statistics, sys
from pathlib import Path

folder=Path(sys.argv[1])
out=Path(sys.argv[2])
build=Path('dist/tree/tree-lock.sha256').read_text().strip()
root=folder/build[:12]
out.mkdir(parents=True,exist_ok=True)
sources={}
by_name={}
for file in root.glob('*.json'):
    entry=json.loads(file.read_text())
    if entry.get('build')!=build or 'case' not in entry:continue
    name=entry['case']
    if name not in by_name or by_name[name][0]<entry['finished']:
        by_name[name]=(entry['finished'],file,entry)

def source(name):
    _,file,row=by_name[name]
    assert row['build']==build and row.get('sameBuild',True)
    assert row['code']==0 or name=='core-quality'
    sources[name]=dict(path=str(file.relative_to(folder)),digest=hashlib.sha256(file.read_bytes()).hexdigest(),code=row['code'])
    return row['observations']

access=source('core-access')['authority.json']
history=source('core-ast')['core-ast-evidence.json']
differences=source('core-differences')['differences.json']
order=source('core-reading')['order.json']
table=source('core-tables')['tables.json']
ocr=source('core-ocr')['ocr.json']
speed=source('core-throughput')
restart=source('core-recovery')['recovery.json']
timing=source('pdfInteractionTiming')['pdf-interaction-timing.json']
kit=source('core-external')['checked.json']
sample=source('core-quality')
hold=source('core-holdout')['checked.json']
assert len(sample['cohort.json'])==80 and len(hold['rows'])==26
assert len(sample['metrics.json']['rejected'])==2
for metric in [sample['metrics.json']['metrics'],hold['metrics']]:
    for k,r in metric.items():
        assert r['passed']+len(set(r['failed']))==r['denominator']
assert len(hold['rows'])==len(set(row['id'] for row in hold['rows']))
assert len(differences)==2 and all(not p['outside'] for d in differences for p in d['pages'])
assert not history['guards']
assert all(s['origin']['kind']=='session' for s in access['scopes'])
protected=[s for s in access['scopes'] if not s['scope'].startswith('resource:')]
expected_scopes=set(('text-sources ocr-candidates signatures layers capabilities overview page text search objects '
                     'annotations fields outline attachments paragraphs tables node content-stream object diagnostics compilation').split())
assert len(protected)==len(expected_scopes) and {s['scope'] for s in protected}==expected_scopes
assert all(s['unauthorized']==s['revoked']=='rejected' for s in protected)
resources=[s for s in access['scopes'] if s not in protected]
assert len(resources)==2 and all(s['raw']=='rejected' for s in resources)
assert len(access['negative'])==5 and history['authority']['actorMismatchRejected']
events=['RED','BLUE','GREEN','GREEN','BLUE','GREEN','GREEN','GREEN','GREEN']
assert [x[0] for x in history['observations']]==events
active=history['counters']['active']
assert not active.get('compilePdfDocumentAst') and not active.get('parsePdfDocumentModel')
expected=['ANNUAL SERVICE REPORT FOR ALL DIVISIONS',*[f'{c} {r}' for c in ['Left','Right','Note'] for r in [1,2,3]],'王明','[1] Audited amounts']
sequence=[x[0] for x in order['projection']]
assert len(sequence)==12 and sequence==expected
t=table['truth']
assert t['cells']==54 and t['missed']==t['extra']==0
assert ocr['first']['items'][0]['text']=='SCANNED BRAVO' and ocr['proof']['text'].count('SCANNED 0042')==1
assert len(kit['printedPages'])==2 and not any(kit['messages'].get(k) for k in ['body','form'])
assert len(speed['first-page.json'])==len(speed['throughput.json'])==3
assert len(restart['restarts'])==5 and len(timing['typing'])==12
lines=['# PDF 引擎质量指标','',f'构建 `{build}`。这是本轮数据覆盖和失败清单，不能将统计脚本成功视为各指标均达标。','',
       '[首轮留出与回归](留出质量明细.md) · [固定样本明细](质量分母与失败项.md) · [样本登记](样本分层基线.json) · [预算](内存与复开预算.md)','']
def row(*columns):return '| '+' | '.join(map(str,columns))+' |'
def header(*cols):lines.extend([row(*cols),row(*['---']*len(cols))])
def ref(k):return '['+k+']('+sources[k]['path']+')'
def metric(group,label,k,records,refname):
    v=records[k]
    lines.append(row(group,label,str(v['passed'])+' / '+str(v['denominator']),'、'.join(v['failed']) or '无',ref(refname)))
header('组别','任务','通过 / 计划','失败或未执行','记录')
for name,k in zip(['正常打开','首页像素','可定位原文','原生编辑及撤销重做','内容写回','其他区域保持','独立严格重开'],
                  ['normalOpen','render','extract','nativeEdit','write','untouched','interoperability']):
    metric('固定',name,k,sample['metrics.json']['metrics'],'core-quality')
for name,k in zip(['正常打开','首页原文','首页像素','元数据编辑','内容写回','全部页面保持','独立严格重开','进程资源预算'],
                  ['open','exact','visuallyClose','edit','write','untouched','interop','bounded']):
    metric('回归',name,k,hold['metrics'],'core-holdout')
def add(s,task,n,total,explanation,key):
    lines.append(row(s,task,f'{n} / {total}',explanation,ref(key)))
add('固定','指定正文写回并重开，含受限任务',sum(r.get('reopened',False) for r in sample['cohort.json']),10,
    '34 号需要口令，61 号为派生文字。两项拒绝均未计成功','core-quality')
add('50 号','已授权 AST 范围查询',len(protected),len(expected_scopes),'逐项核对查询模式和活动来源。结果限于该文件','core-access')
add('50 号','应拒绝的未授权及撤销授权查询',2*len(protected),2*len(expected_scopes),'越权返回 0','core-access')
add('50 号','资源路径阻断原始内容',len(resources),2,'包括改名文件','core-access')
add('50 号','越权与来源冲突',len(access['negative']),5,'、'.join(access['negative']),'core-access')
add('50 号','AST 操作与历史读取检查点',len(events),9,f"活动区内查询 {active['readPdfAgentAst']} 次，整文编译、重新解析和禁止调用各 0 次",'core-ast')
add('50 号','正反向保存并新进程复核',len(differences),2,'逐字检查字符、字形、对象，以及其他页与允许区外像素','core-differences')
add('K106 第 1 页','预标注阅读顺序',sum(a==b for a,b in zip(sequence,expected)),12,'可见内容，行序错误 0。另列绘制序','core-reading')
add('表格组','单元格原文',t['correctText'],54,f"漏 {t['missed']}，多 {t['extra']}",'core-tables')
add('表格组','行列位置',t['correctRowColumn'],54,f"续表 {t['correctContinuations']} / 1，误续 {t['falseContinuations']}",'core-tables')
add('混合扫描','Vision 未确认候选首行',1,1,'固定样本 SCANNED BRAVO。无法据此推断其他图像的识别率','core-ocr')
add('混合扫描','校订后隐藏文字',1,1,'SCANNED 0042 一次，原生文字保留，另核对页面像素','core-ocr')
add('PDFKit '+kit['framework'],'无告警读取、显示及文件打印',2,2,'50 号与 K156。另复核打印文件的文字和颜色','core-external')
add('PDFKit '+kit['framework'],'选区复制并回读',1,1,'独立剪贴板 GREEN','core-external')
add('PDFKit '+kit['framework'],'外部另存后字段值与外观一致',int(kit['offAfterExternalWrite']['correct']),1,
    '关闭勾选后字段和外观状态未同步。独立对照件同样复现' if not kit['offAfterExternalWrite']['correct'] else '无','core-external')
lines+=['','## 资源与耗时','','单位为毫秒，另列峰值和字节数。冷、热分别代表子进程首次执行及进程内再次打开。每种文件 5 对独立试验，按最近秩统计。等待含磁盘和进程调度，CPU 数单列。','']
header('样本','任务','样本数','中位','p95','最大','记录')
def value(s,k,stats,alias):
    lines.append(row(s,k,stats['n'],stats['median'],stats['p95'],stats['max'],ref(alias)))
def measured(s,k,vals,alias):
    a=sorted(vals)
    lines.append(row(s,k,len(a),round(statistics.median(a),3),round(a[math.ceil(.95*len(a))-1],3),round(a[-1],3),ref(alias)))
for r in speed['first-page.json']:
    assert not r['errors']
    for condition,stats in r['summary'].items():
        assert len(r['results'][condition])==5
        for key in ['first144DpiMs','queryMs','editMs','repaintMs','peak','decodedRgbaBytes']:
            value(r['name'],condition+' '+key,stats[key],'core-throughput')
for r in speed['throughput.json']:
    assert len(r['samples'])==5
    for phase in ['stage','encode','cancelAfterSync','syncAndPublish','verify']:
        for kind in ['wall','cpu']:value('千页 '+r['name'],phase+' '+kind,r['breakdown'][phase][kind],'core-throughput')
    for k in ['totalMs','peak','written','tempPeak']:value('千页 '+r['name'],k,r['summary'][k],'core-throughput')
measured('50 号','新进程恢复至首次读到未保存改文',[r['firstReadMs'] for r in restart['restarts']],'core-recovery')
for k in ['selection','typing','dragFrames']:measured('01 桌面',k,timing[k],'pdfInteractionTiming')
lines+=['','## 覆盖限制','','- 上述采样不包含全库逐页 OCR、所有嵌套控件、跨平台字体、真实业务文档的全量审阅或每种打印机。未取得前台输入法的项目不纳入成功数。','- 统计稿只读取同构建数据。异常、超时和环境不可用的采集进程会中止报告或进入失败明细。回归组按文件名摘要去标识。单独列出主动拒绝，不能用受限目标替代可编辑目标。','- 峰值为进程字节数。decodedRgbaBytes 只计首屏已读取的 RGBA，未代表后台全部解码。桌面的原生文字草稿显示时间独立于引擎提交。','']
(out/'quality.md').write_text('\n'.join(lines))
(out/'denominators.json').write_text(json.dumps(dict(build=build,sources=sources,report=hashlib.sha256((out/'quality.md').read_bytes()).hexdigest()),indent=2)+'\n')
print('Verified reporting coverage and recorded failures for',len(sources),'same-build sources')

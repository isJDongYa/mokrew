"""Pair each recorded nonzero result with later runs of the same test and execution mode."""
from collections import defaultdict
from pathlib import Path
import json
import re
import runpy
import sys

guards=runpy.run_path(str(Path(__file__).with_name('check-pdf-core-evidence.py')))
scan,sha,read=map(guards.get,('scan','sha','read'))
# These supplemental suites are relevant to a capability but are not a
# substitute for any required test. The registry decides which are required.
related={
    'core-standard':'223 230','pdfCoreStandard':'223 230','core-replays':'230',
    'alternate-images':'073','arlington-dct-cmyk':'073 076','arlington-jpx-graphics-state':'054 074',
    'arlington-legacy-signatures':'186 188','arlington-legacy-transfer':'076','arlington-popup':'151',
    'arlington-spectral':'076 077','arlington-timestamps':'189','dictionary-atlas':'058',
    'fast-web-copy':'057','pdfImeCancellationReplay':'042','pdfModeDrafts':'042','pdfNativeScrolling':'214',
    'pdfPrintDestinations':'208','pdfSessionDraft':'042','stencil-alternates':'073','stencil-soft-mask':'074',
    'tagEditing':'106 149',
}

def reason(log,result):
    lines=log.splitlines()
    def clean(s):
        text=re.sub(r'(\S*/)?(?:mokrew/)?(scripts/[\w-]+\.mjs)',r'\2',s)
        text=re.sub(r'/(?:Users|private|tmp)/\S+','[工作目录]',text)
        return text.replace('|','／').replace('<','‹').replace('>','›')[:208]
    for pattern in (r'^(?:\w*Error|Error)\b.*',r'^✖ (?!failing tests).*',r'^ *[A-Za-z]*Error[: ].*',r'.*(?:not found|not observed|unavailable|failed|超限).*'):
        match=next((clean(t.strip()) for t in lines if re.match(pattern,t) and t.strip()),None)
        if match:return match
    return '进程超时' if result['code']==124 else '退出码 '+str(result['code'])+'，详见当轮日志'

def write_report(root,output):
    plan=read(root/guards['BRANCHES'])
    registry=defaultdict(list)
    for number,item in plan.items():
        for name in item['runs']:registry[name].append(number)
    failures=[]
    def ref(row):
        stamp,path,result=row
        return dict(record=str(path.relative_to(root)),digest=sha(path),build=result['build'],finished=stamp,
                    code=result['code'],command=result['argv'],inputs=result.get('observedInputs',[]),
                    script=result.get('runnerHash',result.get('scriptHash')),log=result.get('artifacts',{}).get('run.log'))
    archive=scan(root)
    # A CLI test name passed to the desktop launcher never selects the
    # intended scenario. Retain that invocation as a failure, and record
    # the later corrected command separately from an exact replay.
    corrected_commands={('desktop','cid-fonts'):'cidFonts'}
    for alias,rows in sorted(archive.items()):
        for i,row in enumerate(rows):
            _,path,entry=row
            if not entry['code']:continue
            ids=registry[alias] or related.get(alias,'').split()
            # The same alias can name an Electron scenario and a Node test.
            mode=lambda result:'desktop' if result.get('runner') or result['argv'][0]=='zsh' else 'engine'
            history=[r for r in rows[i:] if mode(r[2])==mode(entry)]
            replay=next((r for r in history[1:] if not r[2]['code']),None)
            log=Path(entry['evidence'])/'run.log'
            intact=log.is_file() and sha(log)==entry.get('artifacts',{}).get('run.log')
            message=reason(log.read_text(errors='replace'),entry) if intact else '原日志缺失或摘要不符'
            current=history[-1]
            registered=ref(row)
            current_ref=ref(current)
            missing=sorted(set(registered['inputs'])-set(current_ref['inputs']))
            if not intact:state='原记录需核实'
            elif current[2]['code']:state='尚未通过'
            elif missing:state='缺少原样本复测'
            elif not registered['inputs']:state='复跑通过，原输入未登记'
            else:state='同输入复跑通过'
            corrected=corrected_commands.get((mode(entry),alias))
            alternate=None
            if corrected:
                replacement=[r for r in archive.get(corrected,[]) if r[0]>row[0] and mode(r[2])==mode(entry)]
                if replacement:
                    alternate={'case':corrected,'latest':ref(replacement[-1])}
                    if intact and current[2]['code'] and not replacement[-1][2]['code']:
                        state='原命令无效，已另跑正确场景'
            failures.append(dict(correctedCommand=alternate,case=alias,mode=mode(entry),numbers=ids,required=bool(registry[alias]),
                expected={k:plan[k]['title'] for k in ids},observed=message,failure=registered,
                firstRecovery=ref(replay) if replay else None,latest=current_ref,missing=missing,state=state))
    lines=['# PDF 回归失败与复测','','按发生时间为每次失败配对同一命令分支的首次成功与最新一次运行。引擎和桌面分开记录。'
        '链接中有完整命令、构建摘要、日志位置与输入。编号对应[核心清单的通过条件](../../../PDF_核心引擎能力与AST架构实现清单.md)。',
        '','“补充”标记额外检查。原输入未登记时无法确认两轮使用了完全相同的样本。'
        '执行成功只代表该分支的断言通过，编号状态见[逐项验收记录](逐项验收记录.md)。',
        '','[可机读配对结果](回归缺陷与复测.json) · [测试运行索引](测试运行索引.md)','',
        '| 编号 | 分支 | 失败构建 | 日志摘要 | 首次通过构建 | 最近复测 |','|---|---|---|---|---|---|']
    def link(r,label=None):
        if not r:return '待确认'
        return '['+(label or r['build'][:12])+']('+r['record']+')'
    for f in failures:
        numbers='、'.join('K'+k for k in f['numbers']) or '待分类'
        label=f['case']+' · '+('桌面' if f['mode']=='desktop' else '引擎')+('' if f['required'] else ' · 补充')
        details=link(f['latest'],f['state'])
        if f['correctedCommand']:
            corrected=f['correctedCommand']
            details+=' · '+link(corrected['latest'],corrected['case']+' 退出码 '+str(corrected['latest']['code']))
        lines.append('| '+' | '.join([numbers,label,link(f['failure']),f['observed'],link(f['firstRecovery']),details])+' |')
    (output/'回归缺陷与复测.json').write_text(json.dumps(failures,ensure_ascii=False,indent=2)+'\n')
    (output/'回归缺陷与复测.md').write_text('\n'.join(lines)+'\n')
    return failures

if __name__=='__main__':
    report=Path(sys.argv[1])
    rows=write_report(report,Path(sys.argv[2]) if len(sys.argv)>2 else report)
    print(len(rows),'failures,',sum(not f['latest']['code'] for f in rows),'with later success')

import type { CompatibilityReport, DocumentTarget } from '@mokrew/contracts/document-engine';
import { button, element, textButton } from '@mokrew/workbench/ui/elements';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import { type Fields } from '@mokrew/contracts/field-values';
import { openPathPicker } from '@mokrew/workbench/ui/path-picker';
import type { Workbench } from '@mokrew/growth.web/ui/web';

type Source = { name: string; path?: string; revision: number };

// Keep recipient choices local to the dialog. Neither a check nor choosing a
// recipient changes the active document's layout, defaults or save action.
export function openOfficeReview(app: Workbench, scope: Fields, source: Source, parent: AbortSignal, object?: string) {
  if (parent.aborted || document.querySelector('.office-review[open]')) return;
  const l = (label: Caption) => officeLabel(app,label);
  const title=l(['兼容性检查','Compatibility check']);
  const dialog=element('dialog','word-file-details office-review');
  dialog.setAttribute('aria-label',title);
  const header=element('header');
  const heading=element('div','pdf-signatures-heading');
  heading.append(element('strong','',title),element('small','muted',source.name));
  header.append(heading,button(l(['关闭','Close']),()=>dialog.close(),'x'));
  const body=element('div','word-file-details-body');
  const status=element('p','muted');
  status.setAttribute('role','status');
  const choices=element('div','office-review-choices');
  const results=element('div','office-review-results');
  const footer=element('footer');
  const preview=textButton(l(['预览兼容副本','Preview a compatible copy']),chooseDestination,'files');
  const check=textButton(l(['检查普通保存','Check regular save']),()=>void run(),'file-check');
  body.append(choices,status,results);
  footer.append(preview,check);
  dialog.append(header,body,footer);
  const lifetime=new AbortController();
  const signal=AbortSignal.any([parent,lifetime.signal]);
  const dispose=()=>{lifetime.abort();dialog.remove()};
  parent.addEventListener('abort',dispose,{once:true});
  dialog.addEventListener('close',()=>{parent.removeEventListener('abort',dispose);dispose()},{once:true});
  document.body.append(dialog);
  dialog.showModal();
  const viewId=crypto.randomUUID();
  let current: AbortController | undefined;
  let frozen=false;
  let presets: {target:DocumentTarget; box:HTMLInputElement}[]=[];
  const selected=()=>presets.filter(row=>row.box.checked).map(row=>row.target);
  const busy=(value:boolean)=>{
    check.disabled=value;
    preview.hidden=presets.length===0;
    preview.disabled=value || selected().length!==1;
    for (const row of presets) row.box.disabled=value;
  };
  const error=(failure:unknown)=>{
    if (signal.aborted) return;
    results.replaceChildren();
    status.textContent=failure instanceof Error ? failure.message : String(failure);
    busy(false);
  };
  function offer(targets:readonly DocumentTarget[]) {
    if (presets.length || !targets.length) return;
    choices.append(element('strong','',l(['接收环境','Receiving environments'])));
    presets=targets.map(target=>{
      const box=element('input');
      box.type='checkbox';
      const line=element('label');
      line.append(box,element('span','',[target.product,target.version,target.platform,target.language,target.fonts].join(' · ')));
      choices.append(line);
      box.addEventListener('change',()=>void run());
      return {target,box};
    });
    choices.append(element('small','muted',l(['可同时检查多个环境。要另存兼容副本，请只选一个。','Select any number to check. Select just one to save a compatible copy.'])));
  }
  const local={allowed:l(['允许保存','Save allowed']),blocked:l(['禁止写入','Write blocked']),unknown:l(['写入安全性待核实','Save safety unverified'])};
  const recipient={supported:l(['已核实所选范围','Verified for this scope']),risk:l(['接收端有风险','Receiver at risk']),unknown:l(['接收效果待核实','Receiver unverified'])};
  const effects={loss:l(['可能丢失','Possible loss']),change:l(['变化','Change']),unknown:l(['待核实','Unverified']),
    preserve:l(['保留原样','Preserved']),blocked:l(['阻止','Blocked'])};
  function present(report: CompatibilityReport, destination?:string) {
    offer(report.targets??[]);
    results.replaceChildren();
    status.textContent=(destination ? l(['副本预览','Copy preview']) : l(['普通保存','Regular save']))+
      ' · '+l(['修订 ','Revision '])+report.origin.revision+' · '+report.rulesVersion;
    if (object) results.append(element('p','',l(['关注对象','Selected object'])+' · '+object));
    if (destination) results.append(element('p','',destination));
    for (const row of report.results) {
      const section=element('section');
      section.append(element('strong','',row.target ? row.target.product+' '+row.target.version : l(['当前文档','Current document'])),
        element('p','',local[row.local]+(row.target?' · '+recipient[row.recipient]:'')));
      if (row.unchecked.length) section.append(element('p','',l(['未检查','Unchecked'])+' · '+row.unchecked.join(', ')));
      for (const issue of row.issues) section.append(element('p','',effects[issue.effect]+' · '+issue.object+' · '+issue.code));
      const details=element('details');
      details.append(element('summary','',l(['检查范围与依据','Coverage and evidence'])+' · '+row.checked.length),
        element('p','muted',row.environment),
        element('p','',row.checked.join(', ')));
      for (const d of row.decisions) details.append(element('p','',[d.rule,d.behavior,d.basis,d.evidence].filter(Boolean).join(' · ')));
      section.append(details);
      results.append(section);
    }
    const plan=report.copy;
    if (!destination) return;
    if (!plan) {
      results.append(element('p','',l(['没有可供确认的写出计划，未生成副本。','No output plan is available. No copy was written.'])));
      return;
    }
    const approval=element('section');
    approval.append(element('strong','',l(['请逐项确认副本的变化','Confirm each change to the copy'])));
    const boxes=plan.changes.map(item=>{
      const box=element('input');
      box.type='checkbox';
      const label=element('label');
      label.append(box,element('span','',item));
      approval.append(label);
      box.onchange=()=>{save.disabled=boxes.some(box=>!box.checked)};
      return box;
    });
    const save=textButton(l(['仅写入副本','Save copy only']),()=>{
      if (frozen || signal.aborted || boxes.some(box=>!box.checked)) return;
      frozen=true;
      busy(true);
      save.disabled=true;
      for (const box of boxes) box.disabled=true;
      void app.api<{path:string}>('document.save',{...scope,path:destination,copy:'compatible-copy',
        revision:report.origin.revision,planId:plan.planId,approved:plan.changes},signal).then(saved=>{
        if (signal.aborted) return;
        results.replaceChildren(element('p','',saved.path));
        status.textContent=l(['副本已写入。原稿的保存状态不变。','Copy saved. The original save state is unchanged.']);
      }).catch(error).finally(()=>{frozen=false;busy(false)});
    },'save');
    save.disabled=boxes.length>0;
    approval.append(save);
    results.append(approval);
  }
  async function run(destination?:string) {
    if (signal.aborted || frozen) return;
    current?.abort();
    current=new AbortController();
    const task=AbortSignal.any([signal,current.signal]);
    const targets=selected().map(target=>({...target,purpose:destination?'compatible-copy':'display'}));
    results.replaceChildren();
    status.textContent=l(['正在检查…','Checking…']);
    busy(true);
    try {
      const {content}=await app.api<{content:CompatibilityReport}>('document.preview',{
        ...scope,revision:source.revision,view:'document-compatibility',destination,
        review:{stage:destination?'copy':'save',targets,viewId,object},
      },task);
      if (!task.aborted) present(content,destination);
    } catch(failure) { if (!task.aborted) error(failure) }
    finally { if (!task.aborted) busy(false) }
  }
  function chooseDestination() {
    if (selected().length!==1 || frozen || signal.aborted) return;
    const title=l(['选择副本的新路径','Choose a new destination']);
    let destination:string | undefined;
    openPathPicker(app,{kind:'save',title,path:source.path,workspace:typeof scope.workspace==='string'?scope.workspace:undefined,
      name:source.name.replace(/(\.[^.]+)$/u,'-copy$1'),accept:l(['查看变化','Review changes']),
      async confirm([path]){destination=path},
      accepted(){if (destination) void run(destination)},
    });
  }
  void run();
}

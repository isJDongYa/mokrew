import { button, element } from '@mokrew/workbench/ui/elements';
import { object } from '@mokrew/contracts/field-values';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

// Target changes are read-only. Only the provider can validate the resulting
// adjustment against the source revision and the current font installation.
export function confirmSlideTextFit(app:Workbench, initial:Fields, signal:AbortSignal,
  measure?:(target:Fields)=>Promise<Fields>) {
  signal.throwIfAborted();
  const local=(caption:Caption)=>officeLabel(app,caption);
  const size=(bounds:Fields)=>[bounds.width,bounds.height].map(n=>(Number(n)/360000).toFixed(2)).join(' × ');
  const title=local(['核对文字与框尺寸','Review text and frame size']);
  const dialog=element('dialog','slide-text-fit-dialog');
  dialog.setAttribute('aria-label',title);
  const choices=element('div','office-row');
  const result=element('p');
  result.setAttribute('aria-live','polite');
  const note=element('p');
  const accept=button(local(['调整并提交','Resize and apply']),()=>dialog.close('adjust'),undefined,'primary');
  let plan=initial;
  let target:Fields|undefined;
  let sequence=0;
  function present(value:Fields) {
    plan=value;
    const proposed=object(value.proposed);
    const fixed=object(proposed.adjust);
    const sizeChange=object(proposed.resize).bounds;
    const changed=!!value.combined && (!!fixed.kind || !!sizeChange);
    accept.disabled=!changed;
    accept.hidden=!changed;
    note.hidden=!changed;
    if (changed) {
      result.textContent=sizeChange
        ? size(object(proposed.original))+' → '+size(object(sizeChange))+' cm'
        : local(['字号比例 ','Font scale '])+(Number(proposed.scale)*100).toFixed(1)+'% · '+
          local(['行距缩减 ','Line spacing reduction '])+String(proposed.lineSpaceReduction)+'%';
      note.textContent=Array.isArray(proposed.uncontained) && proposed.uncontained.length
        ? local(['仍有文字超出文本框。提交后会保留全文。','Some text still exceeds the frame. All content will be kept.'])
        : local(['文字和适应设置将一起保存到编辑历史。','Text and fit settings will form one undo step.']);
    } else {
      result.textContent=proposed.temporary
        ? local(['当前使用替代字体，保留原尺寸。','A fallback font is in use. Keep the original size.'])
        : local(['当前排版无需调整或无法确认新尺寸。','The current layout needs no adjustment or the new size cannot be verified.']);
    }
  }
  dialog.append(element('strong','',title));
  if (measure && Array.isArray(initial.targets) && initial.targets.length) {
    const select=element('select');
    select.setAttribute('aria-label',local(['试排目标','Layout target']));
    select.append(new Option(local(['按文稿设置','Document settings']), ''));
    const targets:Fields[]=initial.targets.map(object);
    for (const [index,entry] of targets.entries())
      select.append(new Option([entry.product,entry.version,entry.fonts].join(' · '),String(index)));
    select.addEventListener('change',async()=>{
      const serial=++sequence;
      target=select.value===''?undefined:targets[Number(select.value)];
      accept.disabled=true;
      note.hidden=true;
      result.textContent=local(['正在试排…','Measuring…']);
      try {
        const measured=target?await measure(target):initial;
        if(!signal.aborted && serial===sequence && dialog.open) present(measured);
      } catch(error) {
        if(!signal.aborted && serial===sequence && dialog.open)
          result.textContent=error instanceof Error?error.message:local(['暂时不能试排。','Measurement unavailable.']);
      }
    });
    dialog.append(select);
  }
  dialog.append(result,note);
  present(initial);
  return new Promise<{choice:'adjust'|'text'|'cancel';plan:Fields;target?:Fields}>((resolve,reject)=>{
    const abort=()=>dialog.close('cancel');
    const close=()=>{
      signal.removeEventListener('abort',abort);
      dialog.remove();
      if(signal.aborted) reject(signal.reason);
      else resolve({choice:dialog.returnValue==='adjust' && !accept.disabled?'adjust':dialog.returnValue==='text'?'text':'cancel',plan,target});
    };
    choices.append(button(local(['保留草稿','Keep draft']),abort),
      button(local(['只提交文字','Apply text only']),()=>dialog.close('text')),accept);
    dialog.append(choices);
    document.body.append(dialog);
    dialog.addEventListener('close',close,{once:true});
    signal.addEventListener('abort',abort,{once:true});
    dialog.showModal();
  });
}

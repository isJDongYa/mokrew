import {button,element} from './dom.js';
import {object,officeLabel} from './office-ribbon.js';
import type {Fields,Caption} from './office-ribbon.js';
import type {Workbench} from './web.js';

// Size changes are an explicit choice. Keep the inline draft outside the
// document until a single text-only or combined command has been selected.
export function confirmSlideTextFit(app:Workbench, plan:Fields, signal:AbortSignal) {
  signal.throwIfAborted();
  const local=(caption:Caption)=>officeLabel(app,caption);
  const proposed=object(plan.proposed);
  const size=(bounds:Fields)=>[bounds.width,bounds.height].map(n=>(Number(n)/360000).toFixed(2)).join(' × ');
  const title=local(['按文字调整文本框','Fit frame to text']);
  const dialog=element('dialog','slide-text-fit-dialog');
  dialog.setAttribute('aria-label',title);
  const choices=element('div','office-row');
  const available=!!plan.combined;
  const result=available?size(object(proposed.original))+' → '+size(object(object(proposed.resize).bounds))+' cm'
    :proposed.temporary ? local(['当前使用替代字体，保留原尺寸。','A fallback font is in use. Keep the original size.'])
    :local(['当前排版无需调整或无法确认新尺寸。','The current layout needs no adjustment or the new size cannot be verified.']);
  dialog.append(element('strong','',title),element('p','',result));
  if(available)dialog.append(element('p','',local(['文字和框尺寸将一起保存到编辑历史。','Text and frame size will form one undo step.'])));
  return new Promise<'adjust'|'text'|'cancel'>((resolve,reject)=>{
    const abort=()=>dialog.close('cancel');
    const close=()=>{
      signal.removeEventListener('abort',abort);
      dialog.remove();
      if(signal.aborted)reject(signal.reason);
      else resolve(dialog.returnValue==='adjust' && available?'adjust':dialog.returnValue==='text'?'text':'cancel');
    };
    choices.append(button(local(['保留草稿','Keep draft']),abort),
      button(local(['只提交文字','Apply text only']),()=>dialog.close('text')));
    if(available)choices.append(button(local(['调整并提交','Resize and apply']),()=>dialog.close('adjust'),undefined,'primary'));
    dialog.append(choices);
    document.body.append(dialog);
    dialog.addEventListener('close',close,{once:true});
    signal.addEventListener('abort',abort,{once:true});
    dialog.showModal();
  });
}

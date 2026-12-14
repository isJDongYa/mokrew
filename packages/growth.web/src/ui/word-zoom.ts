import { button, element, field, input } from './dom.js';
import type { Caption, OfficeTools } from './office-ribbon.js';

type ZoomChoice = number | 'width' | 'page' | 'text';
type PageZoom = {
  read: () => { mode: ZoomChoice | 'natural'; percent: number };
  apply: (mode: ZoomChoice) => void;
};

// The status bar, wheel and ribbon share one controller per open document.
const zooms = new WeakMap<HTMLElement,PageZoom>();
export function bindWordZoom(root:HTMLElement, zoom:PageZoom, signal:AbortSignal) {
  zooms.set(root,zoom);
  signal.addEventListener('abort',()=>{
    if (zooms.get(root)===zoom) zooms.delete(root);
  },{once:true});
}

export function wordZoomTools(tools:OfficeTools, root:HTMLElement) {
  const label=(c:Caption)=>tools.label(c);
  const available=zooms.has(root);
  const action=(caption:Caption,icon:string,value:ZoomChoice)=>
    tools.action(caption,icon,()=>zooms.get(root)?.apply(value),{disabled:!available});
  const show=tools.action(['显示比例','Zoom'],'zoom-in',owner=>{
    const zoom=zooms.get(root);
    if (!zoom) return;
    const current=zoom.read();
    const dialog=element('dialog','word-settings word-zoom-dialog');
    const heading=label(['显示比例','Zoom']);
    dialog.setAttribute('aria-label',heading);
    const form=element('form');
    const options=element('div','word-zoom-options');
    const entry=input(label(['百分比','Percent']),String(Math.min(400,Math.max(10,current.percent))),'number');
    entry.min='10';entry.max='400';entry.step='1';entry.required=true;
    const choices: [ZoomChoice,Caption][]=[
      [200,['200%','200%']],[150,['150%','150%']],[125,['125%','125%']],[100,['100%','100%']],[75,['75%','75%']],
      ['width',['页宽','Page width']],['text',['文字宽度','Text width']],['page',['整页','Whole page']],
    ];
    let choice=current.mode==='natural'?current.percent:current.mode;
    const buttons=choices.map(([v,title])=>button(label(title),()=>{
      choice=v;
      if (typeof v==='number') entry.value=String(v);
      refresh();
    }));
    function refresh() {
      buttons.forEach((b,i)=>b.setAttribute('aria-pressed',String(choices[i]![0]===choice)));
    }
    entry.oninput=()=>{choice=entry.valueAsNumber;refresh()};
    refresh();
    options.append(...buttons);
    const footer=element('div','word-settings-footer');
    const ok=button(label(['确定','OK']),()=>{},undefined,'primary-button');
    ok.type='submit';
    footer.append(button(label(['取消','Cancel']),()=>dialog.close()),ok);
    form.append(element('h2','',heading),options,field(label(['百分比（10–400）','Percent (10–400)']),entry),footer);
    dialog.append(form);
    form.onsubmit=e=>{
      e.preventDefault();
      if (zooms.get(root)===zoom) zoom.apply(choice);
      dialog.close();
    };
    dialog.onclose=()=>dialog.remove();
    tools.app.popups.closeAll();
    (owner.closest('.document-pane')??document.body).append(dialog);
    dialog.showModal();
    entry.select();
  },{disabled:!available});
  show.setAttribute('aria-haspopup','dialog');
  return [show,tools.rows([action(['100%','100%'],'ratio',100),action(['页宽','Page width'],'move-horizontal','width')],
    [action(['单页','One page'],'maximize-2','page')])];
}

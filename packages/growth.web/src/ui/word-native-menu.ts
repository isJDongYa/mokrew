import type { MenuAction } from './dom.js';

export type WordMenuEntry = MenuAction & { section:string; group?:string };
type CommandRow = [string,string,string,boolean,boolean|null];

// Selection-dependent commands are re-resolved on every publication, even if
// their captions and availability did not change. Only the current document
// may handle a click from the desktop menu.
export function wordNativeMenu(signal:AbortSignal,active:()=>boolean,
  entries:()=>WordMenuEntry[],before:()=>Promise<boolean>) {
  const publish=window.mokrew?.publishWordMenu;
  const subscribe=window.mokrew?.onWordMenu;
  if(!publish||!subscribe)return ()=>{};
  const token=crypto.randomUUID();
  let frame=0,version=0,last='',commands:WordMenuEntry[]=[];
  const allowed=()=>!signal.aborted&&active()&&!document.querySelector('dialog[open]')&&
    !document.activeElement?.matches('input,textarea,select,[contenteditable=true]:not([data-word-paper-editor],[data-word-paper-text])');
  function send(rows:CommandRow[]) {
    const next=rows.length?JSON.stringify(rows):'';
    if(next===last)return;
    last=next;
    const generation=++version;
    void publish!(token,generation,rows).catch(()=>{if(version===generation)last=''});
  }
  function sync(){
    frame=0;
    if(!allowed()){commands=[];send([]);return}
    commands=entries();
    const rows:CommandRow[]=commands.map(({section,group,label,disabled,checked})=>[
      section,group??'',label.replace(/[\u0000-\u001f\u007f]/gu,' ').slice(0,160),!disabled,checked??null,
    ]);
    send(rows);
  }
  const schedule=()=>{if(!frame&&!signal.aborted)frame=requestAnimationFrame(sync)};
  const release=subscribe((owner,generation,index)=>{
    if(owner!==token||generation!==version||!allowed())return;
    const command=commands[index];
    if(!command||command.disabled)return;
    void before().then(ready=>{
      if(!ready||!allowed()||signal.aborted)return;
      // Resolve the target by the menu path again after composing or reflow.
      const current=entries().find(action=>action.section===command.section&&
        action.group===command.group&&action.label===command.label);
      if(current&&!current.disabled)current.run();
      schedule();
    });
  });
  window.addEventListener('focus',schedule,{signal});
  window.addEventListener('focusin',schedule,{signal});
  window.addEventListener('focusout',schedule,{signal});
  signal.addEventListener('abort',()=>{
    cancelAnimationFrame(frame);
    release();
    commands=[];
    send([]);
  },{once:true});
  return schedule;
}

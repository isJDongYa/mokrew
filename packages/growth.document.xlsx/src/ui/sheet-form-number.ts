/*!
 * Mokrew
 * Copyright (c) 2026 Chen Jiandong
 * SPDX-License-Identifier: LicenseRef-Mokrew-1.0
 *
 * Licensed under the Mokrew License 1.0.
 * Free for personal, non-commercial use. Commercial use requires prior authorization.
 * Third-party materials retain their own terms.
 * https://github.com/isJDongYa/mokrew/blob/main/LICENSE
 */
// The grid is replaced on each accepted edit. Keep only the active number
// control's uncommitted gestures, never the value of a rejected gesture.
type NumberTarget = {
  input:HTMLInputElement;
  sheet:string;
  pane:string;
  drawing:string;
  control:string;
  revision:number;
  value:number;
  write:(value:number)=>Promise<void>|undefined;
};
type Change = number | ((current:number)=>number);
type Edit = { target:NumberTarget; pending:Change[]; expected?:number };

export function sheetFormNumbers() {
  let edit:Edit|undefined;
  let restore:(()=>void)|undefined;
  function reset(editable:boolean) {
    restore=undefined;
    const input=edit?.target.input;
    if(!input || !editable || !input.isConnected || input.disabled || input.ownerDocument.activeElement!==input ||
      input.closest('[data-object-marquee],.is-placing-shape') || input.ownerDocument.querySelector('dialog[open],.overlay-layer > :not(.workbench-hint)'))edit=undefined;
  }
  function register(target:NumberTarget,attach:()=>void) {
    const previous=edit?.target;
    if(!previous || target.input.disabled || previous.input.isConnected || target.revision!==previous.revision+1 ||
      target.sheet!==previous.sheet || target.pane!==previous.pane || target.drawing!==previous.drawing ||
      target.control!==previous.control || target.input.type!==previous.input.type || target.value!==edit?.expected)return;
    restore=()=>{
      if(edit?.target!==previous)return;
      const {input}=target, doc=input.ownerDocument;
      if(doc.activeElement!==doc.body)return;
      attach();
      input.focus({preventScroll:true});
      if(doc.activeElement===input)edit.target=target;
    };
  }
  // Called synchronously, before returning control to another key or click.
  function mounted() {
    const resume=restore;
    restore=undefined;
    resume?.();
  }
  async function apply(target:NumberTarget,change:Change) {
    if(edit?.target===target) {
      edit.pending.push(change);
      return;
    }
    const run:Edit={target,pending:[change]};
    edit=run;
    try {
      while(edit===run && run.pending.length){
        const owner=run.target;
        const next=run.pending.shift();
        if(next===undefined)break;
        const value=typeof next==='number'?next:next(owner.value);
        if(value===owner.value)continue;
        run.expected=value;
        await owner.write(value);
        // A new target means the new AST confirmed this edit and the user
        // has not moved to a different object, sheet, or dialog.
        if(run.target===owner)break;
      }
    } finally {
      if(edit===run)edit=undefined;
    }
  }
  return {reset,register,mounted,apply};
}

// A zoom gesture only changes the visible worksheet. Coalesce the user's
// explicit edits, then use the normal AST transaction when they elect to save.
type NativeView={
  workbookViewId?:number;view?:string;zoomScale?:number;
  zoomScaleNormal?:number;zoomScaleSheetLayoutView?:number;zoomScalePageLayoutView?:number;
};
type Target={id:string;kind?:string;view?:NativeView};
type Change={signature:string;value:number;storage?:string};
const zoomField=(view?:NativeView)=>view?.view==='pageBreakPreview'?'zoomScaleSheetLayoutView'
  :view?.view==='pageLayout'?'zoomScalePageLayoutView':'zoomScaleNormal';
const signature=(view?:NativeView)=>JSON.stringify([view?.workbookViewId??0,zoomField(view),
  view?.zoomScale??100,view?.[zoomField(view)]??null]);

export function worksheetZoomEdits(){
  const pending=new Map<string,Change>();
  function restore(sheet:Target,storage:string){
    // A normal reload keeps the local preference. A different native scale
    // (undo, redo or a concurrent AST edit) invalidates the preference.
    const current=signature(sheet.view);
    const saved=localStorage.getItem(storage+':native');
    if(saved!==null&&saved!==current)localStorage.setItem(storage,String(sheet.view?.zoomScale??100));
    localStorage.setItem(storage+':native',current);
    const edit=pending.get(sheet.id);
    if(edit&&edit.signature!==current)pending.delete(sheet.id);
  }
  function record(sheet:Target,value:number,storage?:string){
    if(sheet.kind&&sheet.kind!=='worksheet')return;
    if(!Number.isInteger(value)||value<10||value>400)return;
    if((sheet.view?.zoomScale??100)===value)pending.delete(sheet.id);
    else pending.set(sheet.id,{signature:signature(sheet.view),value,storage});
  }
  async function flush(sheets:readonly Target[],apply:(command:Record<string,unknown>)=>Promise<void>){
    if(!pending.size)return;
    const captured=[...pending];
    const live=new Map(sheets.map(sheet=>[sheet.id,sheet]));
    const commands=captured.flatMap(([id,edit])=>{
      const sheet=live.get(id);
      if(!sheet||edit.signature!==signature(sheet.view))return [];
      const value=edit.value===100?null:edit.value;
      return [{kind:'sheet.setViewState',sheetId:id,workbookViewId:sheet.view?.workbookViewId??0,
        zoomScale:value,[zoomField(sheet.view)]:value}];
    });
    if(commands.length)await apply({kind:'document.batch',commands});
    for(const [id,edit] of captured){
      if(pending.get(id)!==edit)continue;
      pending.delete(id);
      // Only the active sheet remounts during the transaction. Mark each
      // inactive sheet's new native scale too, so undo cannot revive the
      // pre-save local preference before the user next visits that sheet.
      const sheet=live.get(id);
      if(sheet&&edit.storage&&signature(sheet.view)===edit.signature){
        const value=edit.value===100?undefined:edit.value;
        const next={...sheet.view,zoomScale:value,[zoomField(sheet.view)]:value};
        localStorage.setItem(edit.storage+':native',signature(next));
      }
    }
  }
  return {restore,record,flush};
}

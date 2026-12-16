import type {SheetView,SheetPaneName} from '@mokrew/document/sheet-layout';

// Coalesce explicit view changes. Keep ordinary navigation local and submit
// one AST transaction only when the user elects to save the workbook.
type NativeView=SheetView & {
  workbookViewId?:number;view?:string;zoomScale?:number;
  zoomScaleNormal?:number;zoomScaleSheetLayoutView?:number;zoomScalePageLayoutView?:number;
};
type Target={id:string;kind?:string;view?:NativeView};
type Change={signature:string;value:number;storage?:string};
const zoomField=(view?:NativeView)=>view?.view==='pageBreakPreview'?'zoomScaleSheetLayoutView'
  :view?.view==='pageLayout'?'zoomScalePageLayoutView':'zoomScaleNormal';
const signature=(view?:NativeView)=>JSON.stringify([view?.workbookViewId??0,zoomField(view),
  view?.zoomScale??100,view?.[zoomField(view)]??null]);

type SplitPosition={
  topLeftCell:string; second:string; pane:SheetPaneName; visible:SheetPaneName[];
  active:string; ranges:string[]; activeCellId:number;
};
const splitKey=(view?:NativeView)=>JSON.stringify([view?.workbookViewId??0,view?.topLeftCell,
  view?.pane?.state,view?.pane?.xSplit,view?.pane?.ySplit,view?.pane?.activePane,
  view?.pane?.topLeftCell,view?.selections]);

export function worksheetZoomEdits(){
  const splits=new Map<string,{key:string;position:SplitPosition}>();
  function recordSplit(sheet:Target,position:SplitPosition){
    if(sheet.view?.pane?.state!=='split'||position.activeCellId<0)return;
    splits.set(sheet.id,{key:splitKey(sheet.view),position});
  }
  function trackingSplit(sheet:Target){
    const saved=splits.get(sheet.id);
    if(!saved)return false;
    if(saved.key===splitKey(sheet.view))return true;
    splits.delete(sheet.id);
    return false;
  }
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
    if(!pending.size&&!splits.size)return;
    const captured=[...pending];
    const live=new Map(sheets.map(sheet=>[sheet.id,sheet]));
    const commands:Record<string,unknown>[]=captured.flatMap(([id,edit])=>{
      const sheet=live.get(id);
      if(!sheet||edit.signature!==signature(sheet.view))return [];
      const value=edit.value===100?null:edit.value;
      return [{kind:'sheet.setViewState',sheetId:id,workbookViewId:sheet.view?.workbookViewId??0,
        zoomScale:value,[zoomField(sheet.view)]:value}];
    });
    const positions=[...splits];
    for(const [id,edit] of positions){
      const view=live.get(id)?.view;
      if(view?.pane?.state!=='split'||edit.key!==splitKey(view))continue;
      const p=edit.position;
      const selections=p.visible.map(pane=>pane===p.pane
        ? {pane,activeCell:p.active,activeCellId:p.activeCellId,ranges:p.ranges}
        : view.selections?.find(s=>(s.pane??'topLeft')===pane)??{pane});
      commands.push({kind:'sheet.setViewState',sheetId:id,workbookViewId:view.workbookViewId??0,
        topLeftCell:p.topLeftCell,pane:{...view.pane,topLeftCell:p.second,activePane:p.pane},selections});
    }
    if(commands.length)await apply({kind:'document.batch',commands});
    for(const [id,edit] of positions)if(splits.get(id)===edit)splits.delete(id);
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
  return {restore,record,recordSplit,trackingSplit,flush};
}

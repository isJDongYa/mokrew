import { button,element,field,input,textButton } from './dom.js';
import { officeLabel,type Caption } from './office-ribbon.js';
import type { SheetSelection } from './office-workbench.js';
import type { Workbench } from './web.js';
import { sheetColumn,sheetLimits } from '@mokrew/document/sheet-layout';

type Fields=Record<string,unknown>;
type Available={pivotId:string;name:string;fields:{index:number;name:string}[];error?:string};

export function openPivotSlicerInsertion(app:Workbench,anchor:HTMLElement,selection:SheetSelection,
    query:(fields:Fields,signal:AbortSignal)=>Promise<Fields>,apply:(command:Fields)=>Promise<void>) {
  const label=(caption:Caption)=>officeLabel(app,caption);
  const title=label(['插入透视表切片器','Insert PivotTable slicer']);
  const panel=element('div','menu form-popover sheet-pivot-slicer-editor');
  panel.setAttribute('role','dialog');
  panel.setAttribute('aria-label',title);
  const status=element('p','muted sheet-data-status',label(['正在读取透视表字段…','Reading pivot fields…']));
  status.setAttribute('role','status');
  const fields=element('div','sheet-data-options');
  const menu=element('select');
  const fieldCaption=label(['切片器字段','Slicer field']);
  menu.setAttribute('aria-label',fieldCaption);
  const position=input(label(['锚定单元格','Anchor cell']),
    sheetColumn(Math.min(sheetLimits.columns,selection.column+3))+selection.row);
  position.setAttribute('aria-label',position.placeholder);
  const caption=input(label(['切片器标题','Slicer caption']));
  caption.setAttribute('aria-label',caption.placeholder);
  fields.append(field(fieldCaption,menu),field(position.placeholder,position),field(caption.placeholder,caption));
  const controls=element('div','sheet-data-actions');
  const insert=textButton(label(['插入切片器','Insert slicer']),()=>void create(),'list-filter');
  controls.append(button(app.tr('close'),()=>app.popups.close(true),'x'),insert);
  panel.append(element('strong','',title),status,fields,controls);
  const controller=new AbortController();
  let pivot:Available|undefined;
  let pending=false;
  insert.disabled=true;
  app.popups.open(anchor.getBoundingClientRect(),panel,true,false,'bottom',()=>controller.abort());
  void query({view:'pivotSlicerOptions',sheetId:selection.sheet,cell:selection.cell},controller.signal).then(result=>{
    if(controller.signal.aborted)return;
    pivot=result as unknown as Available;
    if(pivot.error){status.textContent=pivot.error;return}
    status.textContent=pivot.fields.length?pivot.name:label(['缓存中没有可用的切片器字段','The cache has no available slicer fields']);
    menu.append(new Option(label(['请选择字段','Choose a field']),''),...pivot.fields.map(item=>new Option(item.name,String(item.index))));
    menu.addEventListener('change',()=>{insert.disabled=!menu.value||pending});
  }).catch(error=>{
    if(!controller.signal.aborted)status.textContent=error instanceof Error?error.message:String(error);
  });

  async function create(){
    if(pending||!pivot||!menu.value||insert.disabled)return;
    pending=true;
    insert.disabled=true;
    try{
      await apply({kind:'sheet.insertPivotSlicer',sheetId:selection.sheet,pivotId:pivot.pivotId,
        field:Number(menu.value),cell:position.value.trim(),caption:caption.value.trim()});
      if(!controller.signal.aborted)app.popups.close(true);
    }catch(error){
      if(!controller.signal.aborted)status.textContent=error instanceof Error?error.message:String(error);
    }finally{pending=false;insert.disabled=false}
  }
}

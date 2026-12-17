import type {OfficeView} from './office-workbench.js';
import {objectFonts,effectMenu,objectPaint} from './sheet-object-format.js';
import { sheetAxes, sheetDrawingBox, type SheetLayout } from '@mokrew/document/sheet-layout';
import { worksheetWordArt } from '@mokrew/document/drawing/worksheet-shapes';
import { button,element,field,input,updateIconButton } from './dom.js';
import { sheetNoteObjects } from './sheet-note-bubble.js';
import { object,records,stringValue,numeric,type Caption,type OfficeTools,type Fields } from './office-ribbon.js';
import { openShapeGallery } from './sheet-shape-gallery.js';
import { shapePreview } from './sheet-shape-preview.js';

const pixelsPerCm=96/2.54;
const palette=['#347b68','#4472c4','#ed7d31','#7030a0','#87929e','#efb941','#ca5058','#5099ae'];
const sizeLocks=new WeakMap<OfficeTools['app'],string>();
const paintJobs=new WeakMap<HTMLElement,AbortController>();

export function worksheetDrawingTools(tools:OfficeTools,sheet:Fields,drawing:Fields,grid:()=>HTMLElement|undefined,locked:boolean,file:OfficeView['file']) {
  const sheetId=stringValue(sheet.id),tree=object(drawing.tree),transform=object(tree.transform);
  const id=stringValue(drawing.id);
  const shape=drawing.kind==='shape',isGroup=drawing.kind==='group';
  const cmd=(appearance:Fields,drawingId=id)=>({kind:'sheet.setDrawingAppearance',sheetId,drawingId,appearance});
  const apply=(appearance:Fields,drawingId=id)=>tools.dispatch(cmd(appearance,drawingId));
  const edit=(appearance:Fields)=>tools.app.act(()=>apply(appearance));
  const disabled=locked||!id;
  const axes=sheetAxes(object(sheet.layout) as SheetLayout);
  const box=(d:Fields)=>sheetDrawingBox(axes,object(d.anchor));
  const frame=box(drawing);
  const move=anchorCommand(axes,sheetId);
  const bounds=(axis:'width'|'height',caption:Caption)=>{
    const label=tools.label(caption);
    const holder=element('label','sheet-object-size',label);
    const value=()=>String(Math.round(frame[axis]/pixelsPerCm*100)/100);
    const entry=input(label,value(),'number');
    entry.step='0.1';entry.min='0.01';entry.disabled=disabled;
    entry.onkeydown=e=>{
      if (e.key==='Escape') {e.stopPropagation();entry.value=value();entry.blur()}
      if (e.key==='Enter') {e.preventDefault();entry.blur()}
    };
    entry.onchange=()=>{
      const size=Number(entry.value)*pixelsPerCm;
      if (!Number.isFinite(size)||size<=0) {entry.value=value();return}
      const scale=proportional.checked?size/frame[axis]:1;
      const {x,y}=frame.start;
      tools.app.act(()=>tools.dispatch(move(drawing,x,y,axis==='width'?size:frame.width*scale,axis==='height'?size:frame.height*scale)));
    };
    holder.append(entry,document.createTextNode('cm'));
    return holder;
  };
  const proportional=input(tools.label(['锁定纵横比','Lock aspect ratio']),'','checkbox');
  proportional.checked=sizeLocks.get(tools.app)===id;
  proportional.disabled=disabled;
  proportional.onchange=()=>{if(proportional.checked)sizeLocks.set(tools.app,id);else sizeLocks.delete(tools.app)};
  const dimensions=tools.rows([bounds('height',['高度','Height'])],[bounds('width',['宽度','Width'])]);
  const rotate=(angle:number)=>({kind:'sheet.setDrawingRotation',sheetId,drawingId:id,rotation:(numeric(drawing.rotation)+angle+360)%360});
  const sizing=tools.group(['大小','Size'],
    dimensions,field(tools.label(['锁定纵横比','Lock aspect ratio']),proportional),
    ...(drawing.kind==='image'?[tools.action(['重设大小','Reset size'],'scaling',()=>{
      const img=grid()?.querySelector<HTMLImageElement>('[data-drawing-id="'+CSS.escape(id)+'"] img');
      if(!img?.naturalWidth)return;
      tools.app.act(()=>tools.dispatch(move(drawing,frame.start.x,frame.start.y,img.naturalWidth,img.naturalHeight)));
    },{disabled})]:[]));
  const positioning=tools.group(['排列','Arrange'],
    tools.menu(['旋转','Rotate'],'rotate-cw',[
      tools.item(['向左旋转 90°','Rotate left 90°'],disabled?undefined:rotate(-90)),
      tools.item(['向右旋转 90°','Rotate right 90°'],disabled?undefined:rotate(90)),
      tools.item(['水平翻转','Flip horizontal'],disabled||!tree.storage?undefined:cmd({flipH:!transform.flipX})),
      tools.item(['垂直翻转','Flip vertical'],disabled||!tree.storage?undefined:cmd({flipV:!transform.flipY})),
      {label:tools.label(['其他旋转选项…','More rotation options…']),disabled,run:()=>tools.app.form(new DOMRect(innerWidth/2-150,120,0,0),[
        {id:'angle',label:tools.label(['旋转角度','Angle']),type:'number',value:String(numeric(drawing.rotation))},
      ],values=>{
        const angle=Number(values.angle);
        if(!values.angle?.trim()||!Number.isFinite(angle))throw new Error(tools.label(['请输入有效角度','Enter a valid angle']));
        return tools.dispatch({...rotate(0),rotation:(angle%360+360)%360});
      })}
    ]),
    tools.menu(['上移一层','Bring forward'],'bring-to-front',[
      tools.item(['上移一层','Bring forward'],disabled?undefined:cmd({order:'up'})),
      tools.item(['置于顶层','Bring to front'],disabled?undefined:cmd({order:'top'}))
    ],true),
    tools.menu(['下移一层','Send backward'],'send-to-back',[
      tools.item(['下移一层','Send backward'],disabled?undefined:cmd({order:'down'})),
      tools.item(['置于底层','Send to back'],disabled?undefined:cmd({order:'bottom'}))
    ],true),
    tools.action(['选择窗格','Selection pane'],'list',pane),
    tools.action(['对齐','Align'],'align-horizontal-justify-center',a=>pane(a,true),{disabled}),
    tools.action(isGroup?['取消组合','Ungroup']:['组合','Group'],'group',a=>{
      if (isGroup) tools.app.act(()=>tools.dispatch({kind:'sheet.groupDrawings',drawingIds:[id],sheetId}));
      else pane(a,true);
    },{disabled:disabled || !isGroup && !shape}));
  function pane(anchor:HTMLElement,multi=false) {
    openSelectionPane(tools,sheet,grid,locked,anchor,drawing,multi);
  }
  if (!shape) return {sizing,positioning};
  const styleGallery=element('div','sheet-shape-styles');
  for(const [i,color] of palette.entries()) {
    const style={fill:color,stroke:color,lineWidth:1,opacity:.9,dash:'solid'};
    const b=button(tools.label(['图形样式 ','Shape style '])+(i+1),()=>edit(style),undefined,'flat-button');
    b.disabled=disabled;b.replaceChildren(shapePreview('roundRect',28,16,style));styleGallery.append(b);
  }
  const brush=tools.action(['对象格式刷','Shape format painter'],'paintbrush',()=>{
    const surface=grid();if (!surface) return;
    const old=paintJobs.get(surface);
    if (old) {old.abort();return}
    const current=new AbortController(),options={signal:current.signal,capture:true};
    paintJobs.set(surface,current);brush.setAttribute('aria-pressed','true');
    current.signal.onabort=()=>{paintJobs.delete(surface);brush.setAttribute('aria-pressed','false')};
    window.addEventListener('keydown',e=>{if(e.key==='Escape'){e.stopPropagation();current.abort()}},options);
    window.addEventListener('pointerdown',e=>{
      const target=e.target instanceof Element && e.target.closest<HTMLElement>('[data-drawing-id]');
      current.abort();
      if (!target || !surface.contains(target) || target.dataset.drawingKind!=='shape') return;
      e.preventDefault();e.stopImmediatePropagation();
      const src={fill:tree.fill??'none',stroke:tree.stroke??'none',lineWidth:tree.lineWidth??1,
        opacity:Number(tree.opacity??100000)/100000,dash:tree.dash??'solid'};
      tools.app.act(()=>apply(src,target.dataset.drawingId));
    },options);
  },{disabled,pressed:false});
  const styles=tools.group(['形状样式','Shape styles'],brush,effectMenu(tools,false,disabled,edit),
    tools.action(['更改形状','Change shape'],'shapes',a=>openShapeGallery(tools,a,t=>edit({geometry:t.geometry}),true),{disabled:disabled||tree.textBox===true||tree.storage!=='sp'}),
    tools.action(['编辑顶点','Edit points'],'pen-tool',anchor=>{
      const points=records(records(object(tree.custom).paths)[0]?.points);
      const path=points.length?points.map(p=>p.x+','+p.y).join('\n'):'0,0\n100,0\n100,100\n0,100';
      tools.app.form(anchor,[{id:'points',label:tools.label(['顶点坐标（百分比，每行 x,y）','Vertices in percent, one x,y pair per line']),type:'textarea',value:path}],
        values=>apply({geometry:'freeform',points:values.points!.trim().split(/\n/u).map(s=>{
          const [x,y]=s.split(/[,，]/u).map(Number);return {x,y};
        })}));
    },{disabled:disabled||tree.storage!=='sp'||tree.textBox===true}),styleGallery,
    tools.form(['形状填充','Shape fill'],'paint-bucket',[
      {id:'fill',label:['填充色','Fill color'],type:'color',value:stringValue(tree.fill)||'#4472c4'},
      {id:'percent',label:['透明度 (%)','Transparency (%)'],type:'number',value:String(100-Number(tree.opacity??100000)/1000)}
    ],disabled?undefined:v=>cmd({fill:v.fill,opacity:1-Number(v.percent)/100})),
    tools.form(['形状轮廓','Shape outline'],'pen-line',[
      {id:'stroke',label:['轮廓色','Outline color'],type:'color',value:stringValue(tree.stroke)||'#376892'},
      {id:'width',label:['粗细 (pt)','Width (pt)'],type:'number',value:String(Number(tree.lineWidth??1)*.75)},
      {id:'dash',label:['线型','Line style'],value:stringValue(tree.dash)||'solid',options:[['solid',['实线','Solid']],['dash',['虚线','Dash']],['dot',['点线','Dot']]]}
    ],disabled?undefined:v=>cmd({stroke:v.stroke,lineWidth:Number(v.width)/.75,dash:v.dash})));
  if (!tree.text && tree.storage!=='sp') return {styles,sizing,positioning};
  const p=records(tree.paragraphs)[0]??{},run=records(p.runs)[0]??{};
  const range=object(drawing.textRange);
  const text=(values:Fields)=>edit({text:{...values,...(range.start!==undefined?{range}:{})}});
  const textOptions=tools.group(['文字工具','Text tools'],
    ...objectFonts(tools,records(tree.paragraphs),range,disabled,text),
    ...([['bold','加粗','B','bold'],['italic','斜体','I','italic'],['underline','下划线','U','underline'],['strike','删除线','S','strikethrough']] as const)
      .map(([key,zh,,icon])=>tools.action(['文字'+zh,icon],icon,()=>text({[key]:!run[key]}),{disabled,pressed:!!run[key],compact:true})),
    objectPaint(tools,run,false,disabled,text,file),objectPaint(tools,run,true,disabled,text,file),
    effectMenu(tools,true,disabled,v=>{
      if(range.start!==undefined&&v.rotation3d)throw new Error(tools.label(['三维旋转适用于整个文本框','Select the entire text box for 3D rotation']));
      text(v);
    }),
    tools.menu(['艺术字样式','WordArt styles'],'type',[
      ...palette.map((color,i)=>({label:tools.label(['艺术字样式 ','WordArt style '])+(i+1),disabled,run:()=>text({
        color,bold:true,outline:{color:palette[(i+2)%palette.length],width:1.2,dash:'solid'},effect:{kind:i%2?'outerShdw':'glow',color,amount:4}})})),
      {label:tools.label(['恢复普通文字','Reset text style']),disabled,run:()=>text({clear:true})},
    ]),
    tools.action(['清除文字格式','Clear text formatting'],'eraser',()=>text({clear:true}),{disabled,compact:true}),
    tools.select(['文字水平对齐','Horizontal text alignment'],stringValue(p.alignment)||'l',[
      ['l',['左对齐','Left']],['ctr',['居中','Center']],['r',['右对齐','Right']],['just',['两端对齐','Justify']]
    ],disabled?undefined:align=>text({align})),
    tools.select(['文字垂直对齐','Vertical text alignment'],stringValue(tree.valign)||'t',[
      ['t',['顶端','Top']],['ctr',['居中','Middle']],['b',['底端','Bottom']]
    ],disabled?undefined:valign=>text({valign})),
    tools.action(['增加文字缩进','Increase text indent'],'indent-increase',()=>text({indent:Math.min(200,numeric(p.indent)+8)}),{disabled,compact:true}),
    tools.action(['减少文字缩进','Decrease text indent'],'indent-decrease',()=>text({indent:Math.max(0,numeric(p.indent)-8)}),{disabled:disabled||!p.indent,compact:true}),
    tools.select(['文字转换','Text transform'],stringValue(tree.wordArtPreset),[['',['无转换','No transform']],
      ...worksheetWordArt.map(name=>[name,[name.slice(4),name.slice(4)]] as const)],disabled?undefined:preset=>text({preset})));
  return {styles,textOptions,sizing,positioning};
}

function anchorCommand(axes:ReturnType<typeof sheetAxes>,sheetId:string) {
  return (o:Fields,x:number,y:number,width:number,height:number)=>{
    const column=axes.columns.at(x),row=axes.rows.at(y);
    return {kind:'sheet.setDrawingAnchor',sheetId,drawingId:o.id,anchor:{kind:'oneCell',
      from:{row,column,columnOffset:x-axes.columns.offset(column),rowOffset:y-axes.rows.offset(row)},width,height}};
  };
}

export function openSelectionPane(tools:OfficeTools,sheet:Fields,grid:()=>HTMLElement|undefined,locked:boolean,anchor:HTMLElement,drawing?:Fields,multi=false) {
    const sheetId=stringValue(sheet.id),id=stringValue(drawing?.id);
    const objects=records(sheet.drawings),hidden=records(sheet.hiddenDrawings);
    const axes=sheetAxes(object(sheet.layout) as SheetLayout);
    const box=(d:Fields)=>sheetDrawingBox(axes,object(d.anchor));
    const move=anchorCommand(axes,sheetId);
    const panel=element('div','menu form-popover sheet-selection-pane');
    const heading=tools.label(multi?['对齐与组合','Align and group']:['选择窗格','Selection pane']);
    panel.setAttribute('role','dialog');panel.setAttribute('aria-label',heading);
    const selected=new Set<Fields>(drawing?[drawing]:[]);
    const body=element('div','sheet-selection-objects');
    panel.append(element('strong','',heading),body);
    for (const obj of [...objects,...hidden].reverse()) {
      const row=element('div','sheet-selection-row');
      const name=stringValue(obj.name);
      const check=input(name,'','checkbox');
      check.checked=obj.id===id;
      check.disabled=!!obj.hidden;
      check.onchange=()=>{if (check.checked) selected.add(obj);else selected.delete(obj)};
      const pick=button(name,()=>{
        const item=grid()?.querySelector<HTMLElement>('[data-drawing-id="'+CSS.escape(stringValue(obj.id))+'"]');
        if (!item) return;
        tools.app.popups.close();item.focus();
        item.dispatchEvent(new KeyboardEvent('keydown',{key:'Enter',bubbles:true}));
      },undefined,'flat-button');
      pick.disabled=!!obj.hidden;
      const toggle=button(tools.label(obj.hidden?['显示 ','Show ']:['隐藏 ','Hide '])+name,()=>{
        tools.app.popups.close();tools.app.act(()=>tools.dispatch({kind:'sheet.setDrawingAppearance',sheetId,drawingId:obj.id,appearance:{hidden:!obj.hidden}}));
      },obj.hidden?'eye-off':'eye','flat-button');
      toggle.disabled=locked;
      row.append(check,pick,toggle);body.append(row);
    }
    const actions=element('div','sheet-alignment-actions');
    const status=element('output');
    function arrange(action:string) {
      const list=[...selected];
      if (!list.length || list.length<(action==='snap'?1:action.startsWith('distribute')?3:2)) {
        status.textContent=tools.label(['请选择足够数量的对象','Select more objects']);return;
      }
      if (action==='group') {
        if (list.some(d=>d.kind!=='shape')) {status.textContent=tools.label(['请选择形状或文本框','Select shapes or text boxes']);return}
        tools.app.popups.close();
        tools.app.act(()=>tools.dispatch({kind:'sheet.groupDrawings',sheetId,drawingIds:list.map(d=>d.id)}));
        return;
      }
      const frame=box(list[0]!);
      const boxes=list.map(d=>({d,...box(d)}));
      const left=Math.min(...boxes.map(b=>b.start.x)),right=Math.max(...boxes.map(b=>b.start.x+b.width));
      const top=Math.min(...boxes.map(b=>b.start.y)),bottom=Math.max(...boxes.map(b=>b.start.y+b.height));
      const horizontal=action==='distributeX';
      if (action.startsWith('distribute')) boxes.sort((a,b)=>horizontal?a.start.x-b.start.x:a.start.y-b.start.y);
      const gap=((horizontal?right-left:bottom-top)-boxes.reduce((sum,b)=>sum+(horizontal?b.width:b.height),0))/(boxes.length-1);
      let cursor=horizontal?left:top;
      const commands=boxes.flatMap(b=>{
        let {x,y}=b.start,{width,height}=b;
        if (action==='left') x=left;
        if (action==='center') x=(left+right-width)/2;
        if (action==='right') x=right-width;
        if (action==='top') y=top;
        if (action==='middle') y=(top+bottom-height)/2;
        if (action==='bottom') y=bottom-height;
        if (action==='distributeX') {x=cursor;cursor+=width+gap}
        if (action==='distributeY') {y=cursor;cursor+=height+gap}
        if (action==='width'||action==='both') width=frame.width;
        if (action==='height'||action==='both') height=frame.height;
        if (action==='snap') {x=axes.columns.offset(axes.columns.at(x));y=axes.rows.offset(axes.rows.at(y))}
        return x===b.start.x && y===b.start.y && width===b.width && height===b.height ? [] : [move(b.d,x,y,width,height)];
      });
      tools.app.popups.close();
      if(commands.length) tools.app.act(()=>tools.dispatch({kind:'document.batch',commands}));
    }
    for (const [key,zh,en] of [
      ['left','左对齐','Left'],['center','水平居中','Center'],['right','右对齐','Right'],
      ['top','顶端对齐','Top'],['middle','垂直居中','Middle'],['bottom','底端对齐','Bottom'],
      ['distributeX','横向分布','Distribute horizontally'],['distributeY','纵向分布','Distribute vertically'],
      ['width','等宽','Same width'],['height','等高','Same height'],['both','等尺寸','Same size'],
      ['snap','对齐网格','Snap to grid'],['group','组合所选','Group selected'],
    ] as const) {
      const b=button(tools.label([zh,en]),()=>arrange(key),undefined,'flat-button');
      b.disabled=locked;actions.append(b);
    }
    actions.append(button(tools.label(['显示网格','Show grid']),()=>{
      const view=object(sheet.view);
      tools.app.act(()=>tools.dispatch({kind:'sheet.setViewState',sheetId,workbookViewId:numeric(view.workbookViewId),showGridLines:view.showGridLines===false}));
      tools.app.popups.close();
    },undefined,'flat-button'));
    panel.append(actions,status);
    tools.app.popups.open(anchor.getBoundingClientRect(),panel);
}

type ToolPane='selection'|'data';
const lastPane=new WeakMap<HTMLElement,ToolPane>();
const bindings=new WeakMap<HTMLElement,()=>void>();
const removeUpdates=new WeakMap<HTMLElement,()=>void>();

export function sheetTaskPanes(view:OfficeView,sheet:Fields,grid:()=>HTMLElement|undefined,locked:boolean,
  locate:(id:string,ref:string)=>void,drawing?:Fields){
  const {tools}=view;
  const workspace=()=>grid()?.closest<HTMLElement>('.office-workspace');
  const current=()=>workspace()?.querySelector<HTMLElement>(':scope > .worksheet-task-pane');
  const titles={selection:tools.label(['选择窗格','Selection pane']),data:tools.label(['数据管理','Data management'])};
  const prop=tools.label(['属性','Properties']);
  const notes=()=>sheetNoteObjects(grid());
  const toggle=tools.action(['任务窗格','Task pane'],'panel-right',()=>{
    const owner=workspace();
    if(!owner)return;
    if(current())close();
    else if(view.show('properties'))view.toggle('properties');
    else show(lastPane.get(owner)??'selection');
  });
  const data=tools.action(['数据管理','Data management'],'database',()=>show('data'));
  function openProperties(){
    close(false);
    view.toggle('properties');
  }
  const properties=tools.action(['属性窗格','Properties pane'],'panel-right',openProperties,{pressed:view.show('properties')});
  function sync(){
    const pane=current();
    toggle.setAttribute('aria-pressed',String(!!pane||view.show('properties')));
    data.setAttribute('aria-pressed',String(pane?.dataset.pane==='data'));
  }
  function close(focus=true){
    const node=current();
    if(!node)return;
    removeUpdates.get(node)?.();
    node.remove();
    const owner=workspace();
    if(owner)bindings.get(owner)?.();
    if(focus&&!notes()?.focus()){
      const target=grid()?.querySelector<HTMLElement>('.office-active-object,.worksheet-cell-input:not(:disabled),.worksheet-pane[data-active-pane] .worksheet-scroll');
      target?.focus({preventScroll:true});
    }
  }
  function show(kind:ToolPane){
    const owner=workspace(),surface=grid();
    if(!owner||!surface)return;
    if(view.show('properties'))view.toggle('properties');
    const node=current()??element('aside','worksheet-task-pane');
    removeUpdates.get(node)?.();
    const controller=new AbortController();
    removeUpdates.set(node,()=>controller.abort());
    node.dataset.pane=kind;
    node.dataset.sheet=stringValue(sheet.id);
    node.dataset.revision=surface.dataset.documentRevision;
    node.dataset.drawing=stringValue(drawing?.id);
    lastPane.set(owner,kind);
    const content=element('div','worksheet-task-content');
    const header=element('div','office-side-title');
    const title=titles[kind];
    node.setAttribute('aria-label',title);
    const choose=button(title,()=>tools.app.popups.menu(choose,[
      {label:titles.selection,checked:kind==='selection',icon:'mouse-pointer',run:()=>show('selection')},
      {label:titles.data,checked:kind==='data',icon:'database',run:()=>show('data')},
      {label:prop,icon:'sliders-horizontal',disabled:!!notes()?.active(),run:openProperties},
    ]),'chevron-down','worksheet-task-choose');
    choose.prepend(element('strong','',title));
    choose.setAttribute('aria-haspopup','menu');
    const pin=button(tools.label(['固定窗格','Pin pane']),()=>{
      node.classList.toggle('floating');
      pin.setAttribute('aria-pressed',String(!node.classList.contains('floating')));
    },'pin');
    pin.setAttribute('aria-pressed',String(!node.classList.contains('floating')));
    header.append(choose,pin,button(tools.label(['关闭任务窗格','Close task pane']),()=>close(),'x'));
    content.append(header);
    const rail=element('div','worksheet-task-rail');
    const select=button(titles.selection,()=>show('selection'),'mouse-pointer');
    const inspect=button(prop,openProperties,'sliders-horizontal');
    const manage=button(titles.data,()=>show('data'),'database');
    select.setAttribute('aria-pressed',String(kind==='selection'));
    manage.setAttribute('aria-pressed',String(kind==='data'));
    const refreshProp=()=>{inspect.disabled=!!notes()?.active()};
    refreshProp();surface.addEventListener('worksheet-note-selection',refreshProp,{signal:controller.signal});
    rail.append(select,inspect,manage);
    node.replaceChildren(content,rail);
    if(kind==='selection')objects(surface,content,controller.signal);
    else {
      const list=element('div','worksheet-task-data');
      list.append(element('strong','',String(sheet.name)));
      for(const [key,zh,en] of [['tables','表格','Tables'],['pivotTables','数据透视表','PivotTables'],['dataValidations','数据验证','Validation rules']] as const){
        list.append(element('p','muted',tools.label([zh,en])+' · '+records(sheet[key]).length));
        for(const item of records(sheet[key]).slice(0,100))list.append(element('div','',String(item.name??item.range??item.ranges??'')));
      }
      content.append(list);
    }
    if(!node.isConnected)owner.append(node);
    bindings.get(owner)?.();
  }

  function objects(surface:HTMLElement,content:HTMLElement,signal:AbortSignal){
    const sheetId=stringValue(sheet.id);
    const list=element('div','worksheet-task-objects');
    const heading=tools.label(['文档中的对象','Objects in this document']);
    list.setAttribute('aria-label',heading);
    list.setAttribute('role','group');
    const marks=object(sheet.review);
    const comments=new Map<string,string>();
    for(const note of records(marks.classicComments)){
      const ref=stringValue(note.ref);
      if(ref)comments.set(ref,note.threadFallback?stringValue(note.text):'');
    }
    for(const thread of records(marks.conversations)){
      const ref=stringValue(thread.reference);
      if(ref&&!comments.has(ref))comments.set(ref,'');
    }
    const updates:(()=>void)[]=[];
    function row(name:string,pick:()=>void,flip:()=>void){
      const item=element('div','worksheet-task-object');
      const label=button(name,pick,undefined,'flat-button');
      const eye=button(name,flip,'eye');
      item.append(label,eye);list.append(item);
      return {label,eye,update:(active:boolean,visible:boolean)=>{
        label.setAttribute('aria-pressed',String(active));
        updateIconButton(eye,tools.label(visible?['隐藏 ','Hide ']:['显示 ','Show '])+name,visible?'eye':'eye-off');
      }};
    }
    for(const [i,[ref,fallback]] of [...comments].entries()){
      const name='Comment '+(i+1);
      const control=row(name,()=>{
        if(!surface.querySelector('td[data-cell="'+CSS.escape(ref)+'"] .worksheet-review-marker'))locate(sheetId,ref);
        notes()?.pick({name,ref,fallback});
        notes()?.focus();
      },()=>notes()?.show([ref],!notes()?.visible(ref)));
      control.label.dataset.commentCell=ref;
      updates.push(()=>control.update(notes()?.active()?.ref===ref,!!notes()?.visible(ref)));
    }
    surface.addEventListener('worksheet-note-selection',()=>updates.forEach(f=>f()),{signal});
    const drawings=[...records(sheet.drawings),...records(sheet.hiddenDrawings)].reverse();
    const appearance=(d:Fields,change:Fields)=>({kind:'sheet.setDrawingAppearance',sheetId,drawingId:d.id,appearance:change});
    const edit=(d:Fields,change:Fields)=>tools.app.act(()=>tools.dispatch(appearance(d,change)));
    for(const d of drawings){
      const name=stringValue(d.name)||stringValue(d.id);
      const control=row(name,()=>{
        const item=surface.querySelector<HTMLElement>('[data-drawing-id="'+CSS.escape(stringValue(d.id))+'"]');
        if(!item)return;
        notes()?.pick();
        item.focus();
        item.dispatchEvent(new KeyboardEvent('keydown',{key:'Enter',bubbles:true}));
      },()=>edit(d,{hidden:!d.hidden}));
      control.eye.disabled=locked;
      control.label.disabled=!!d.hidden;
      updates.push(()=>control.update(d.id===drawing?.id&&!notes()?.active(),!d.hidden));
    }
    const order=element('div','worksheet-task-order',tools.label(['叠放次序','Stacking order']));
    const position=drawings.findIndex(d=>d.id===drawing?.id);
    for(const [direction,caption] of [['down',['下移一层','Send backward']],['up',['上移一层','Bring forward']]] as const){
      const arrow=button(tools.label(caption),()=>{if(drawing)edit(drawing,{order:direction})},'chevron-'+direction);
      updates.push(()=>{arrow.disabled=locked||!!notes()?.active()||position<0||(direction==='up'?position===0:position===drawings.length-1)});
      order.append(arrow);
    }
    const actions=element('div','worksheet-task-all');
    for(const visible of [true,false]){
      const all=button(tools.label(visible?['全部显示','Show all']:['全部隐藏','Hide all']),()=>{
        const commands=locked?[]:drawings.filter(d=>!!d.hidden===visible).map(d=>appearance(d,{hidden:!visible}));
        if(commands.length)tools.app.act(async()=>{
          await tools.dispatch({kind:'document.batch',commands});
          if(current()?.dataset.sheet===sheetId)notes()?.show([...comments.keys()],visible);
        });
        else notes()?.show([...comments.keys()],visible);
      },undefined,'flat-button');
      all.disabled=!comments.size&&(locked||!drawings.length);
      actions.append(all);
    }
    updates.forEach(f=>f());
    content.append(element('span','',heading),list,order,actions);
  }
  const owner=workspace(),existing=current();
  if(owner)bindings.set(owner,sync);
  if(existing&&(existing.dataset.sheet!==sheet.id||existing.dataset.revision!==grid()?.dataset.documentRevision||
    existing.dataset.drawing!==stringValue(drawing?.id)))show(existing.dataset.pane==='data'?'data':'selection');
  sync();
  return {toggle,data,properties};
}

import { sheetTextTools } from './sheet-text-tools.js';
import { sheetFillTools } from './sheet-fill-tools.js';
import { sheetAddress,sheetColumn,sheetRange } from '@mokrew/document/sheet-layout';
import { button,element,field,input,type MenuAction } from './dom.js';
import { object,records,stringValue,type Caption,type Fields,type OfficeTools } from './office-ribbon.js';
import type { SheetSelection } from './office-workbench.js';

type Read=(request:Fields)=>Promise<Fields>;
type Operation='rank'|'count'|'markDuplicate'|'markUnique'|'extractDuplicate'|'extractUnique';
type Scalar=string|number|boolean|null;

function scalar(cell:Fields):Scalar {
  const c=object(cell.content);
  if(c.kind==='blank')return null;
  if(c.kind==='number'||c.kind==='boolean')return c.value as Scalar;
  return stringValue(object(c.value).text??cell.display??c.value);
}
function key(v:Scalar) {
  return typeof v+':'+String(v).toLocaleLowerCase();
}
function freshSheet(sheets:Fields[],base:string){
  const names=new Set(sheets.map(s=>s.name));
  let name=base;
  for(let i=2;names.has(name);i++)name=base+i;
  return name;
}

export function rangeOperations(tools:OfficeTools,read:Read,sheets:Fields[],selected:()=>SheetSelection|undefined) {
  const label=(zh:string,en:string)=>tools.label([zh,en]);
  const active=()=>{
    const selection=selected();
    if(!selection)throw new Error(label('请选择数据区域','Select a data range'));
    return selection;
  };
  const verify=(selection:SheetSelection)=>{
    const target=active();
    if(target.sheet!==selection.sheet||target.range!==selection.range||target.cell!==selection.cell||
      JSON.stringify(target.ranges)!==JSON.stringify(selection.ranges))
      throw new Error(label('选区已更改，请重试','Selection changed. Try again.'));
  };
  const batch=async(commands:Fields[])=>{
    if(commands.length)await tools.dispatch(commands.length===1?commands[0]!:{kind:'document.batch',commands});
  };
  const source=async(sheet:string,range:string)=>{
    const data=object((await read({view:'foreign-clipboard',sheet,range})).content);
    const cells=records(data.cells);
    if(!cells.length)throw new Error(label('请选择较小的连续区域','Choose a smaller continuous range'));
    if(cells.some(c=>c.unavailable))throw new Error(label('源区域有尚未计算的公式','The source contains unevaluated formulas'));
    return cells.map(c=>({value:scalar(c),ref:sheetColumn(Number(c.column))+c.row}));
  };
  const remove=(scope:string)=>tools.app.act(async()=>{
    const selection=active();
    const result=await read({view:'selection-remove',sheet:selection.sheet,ranges:selection.ranges??[selection.range],scope});
    verify(selection);
    await batch(records(result.commands));
  });
  const textTools=sheetTextTools(tools,active,read,batch);
  const fillTools=sheetFillTools(tools,active,read,batch);
  const branch=(zh:string,en:string,children:MenuAction[]):MenuAction=>({label:label(zh,en),children,run:()=>{}});
  const textMenus=[
    branch('插入文本','Insert text',textTools('insert')),
    branch('删除与清空','Delete and clear',textTools('clean')),
    branch('大小写转换','Change case',textTools('changeCase')),
    branch('标点转换','Convert punctuation',textTools('punctuation')),
    branch('格式与公式','Formats and formulas',textTools('convert')),
    branch('提取文本','Extract text',textTools('extract')),
  ];
  const clear=(locked:boolean,extras:MenuAction[]=[])=>{
    const selection=selected();
    const areas=selection?(selection.ranges?.length?selection.ranges:[selection.range]).map(sheetRange):[];
    const review=object(sheets.find(item=>item.id===selection?.sheet)?.review);
    const annotated=[...records(review.classicComments),...records(review.conversations)].some(item=>{
      const pos=sheetAddress(stringValue(item.ref??item.reference));
      return pos&&areas.some(area=>area&&pos.row>=area.start.row&&pos.row<=area.end.row&&
        pos.column>=area.start.column&&pos.column<=area.end.column);
    });
    const readOnly=!selection||selection.writable===false;
    const action=(id:string,zh:string,en:string,icon?:string,disabled=readOnly):MenuAction=>
      ({label:label(zh,en),icon,disabled,run:()=>remove(id)});
    const submenu=(zh:string,en:string,icon:string,children:MenuAction[]):MenuAction=>
      ({...branch(zh,en,children),icon,disabled:readOnly});
    return tools.menu(['清除','Clear'],'eraser',[
      action('all','清除全部','Clear all','eraser',locked||readOnly),
      action('styles','清除格式','Clear formatting','paintbrush',locked||readOnly),
      action('contents','清除内容','Clear contents','delete'),
      action('constants','清除数据(保留公式)','Clear data (keep formulas)','table-2'),
      action('formulas','清除公式(仅保留值)','Clear formulas (keep values)','function-square'),
      submenu('清除重复值','Clear duplicates','copy',[
        action('keepFirst','保留第一次出现值','Keep first occurrence'),
        action('keepLast','保留最后一次出现值','Keep last occurrence'),
      ]),
      action('errors','清除错误值','Clear errors','circle-alert'),
      action('validation','清除数据验证','Clear validation','list-checks',locked||readOnly),
      action('notes','清除批注','Clear comments','message-square',locked||readOnly||!annotated),
      submenu('选择性清除','Clear by character type','mouse-pointer-2',textTools('selective')),
      submenu('清除特殊字符','Clear special characters','type',textTools('special')),
      {...submenu('清除部分文本','Clear part of text','text-cursor-input',textTools('partial')),separated:true},
      ...extras,
    ]);
  };

  const toLinks=()=>tools.app.act(async()=>{
    const selection=active();
    const commands:Fields[]=[];
    for(const range of selection.ranges??[selection.range]){
      for(const {ref,value} of await source(selection.sheet,range)){
        if(typeof value!=='string')continue;
        const text=value.trim();
        const target=/^(?:https?:\/\/|mailto:|file:\/\/)/iu.test(text)?text:/^www\./iu.test(text)?'https://'+text:
          /^[^\s@]+@[^\s@]+\.[^\s@]+$/u.test(text)?'mailto:'+text:undefined;
        if(target)commands.push({kind:'sheet.setHyperlink',sheetId:selection.sheet,range:ref,target,display:value});
      }
    }
    verify(selection);
    if(!commands.length)throw new Error(label('未找到有效网址或电子邮箱','No web or email addresses found'));
    await batch(commands);
  });

  const compute=async(anchor:HTMLElement,op:Operation)=>{
    const selection={...active()},sheet=selection.sheet,range=selection.range;
    const initial=sheetRange(range);
    const marking=op.startsWith('mark'),unique=op.endsWith('Unique'),ranking=op==='rank';
    const comparing=marking||op.startsWith('extract');
    const areas=selection.ranges?.length?selection.ranges:[range];
    if(!initial||areas.length>(comparing?2:1))throw new Error(label('请选择连续区域','Choose a continuous range'));
    const names:Record<Operation,Caption>={
      rank:['计算并录入排名','Calculate ranks'],count:['重复项统计','Duplicate counts'],
      markDuplicate:['标记重复数据','Mark duplicates'],markUnique:['标记唯一数据','Mark unique values'],
      extractDuplicate:['提取重复数据','Extract duplicates'],extractUnique:['提取唯一数据','Extract unique values'],
    };
    const title=tools.label(names[op]);
    const panel=element('div','menu form-popover sheet-range-analysis sheet-local-dialog');
    panel.setAttribute('role','dialog');panel.setAttribute('aria-label',title);
    const options=element('div','sheet-range-fields sheet-local-body sheet-text-fields');
    const select=(caption:string,choices:string[][])=>{
      const control=element('select');
      control.setAttribute('aria-label',caption);
      for(const [id,text] of choices)control.append(new Option(text,id));
      return control;
    };
    const option=(control:HTMLInputElement)=>{
      const wrapper=element('label','office-flatten-option');
      wrapper.append(control,element('span','',control.getAttribute('aria-label')!));
      return wrapper;
    };
    const scope=select(label('对比范围','Scope'),[
      ['range',label('单区域','Single range')],['ranges',label('两区域','Two ranges')],
      ['sheet',label('单工作表','Single sheet')],['sheets',label('两工作表','Two sheets')],
      ...(unique?[['cells',label('单元格','Cells')]]:[]),
    ]);
    if(areas.length===2)scope.value='ranges';
    const rangeInput=input(label('列表区域','List range'),areas[0]??range);
    const otherInput=input(label('对比区域','Reference range'),areas[1]??'');
    const sheetOptions=sheets.filter(s=>s.kind!=='chartSheet'&&s.state!=='hidden'&&s.state!=='veryHidden')
      .map(s=>[stringValue(s.id),stringValue(s.name)]);
    const firstSheet=select(label('列表工作表','List sheet'),sheetOptions);
    const otherSheet=select(label('对比工作表','Reference sheet'),sheetOptions);
    firstSheet.value=sheet;
    otherSheet.value=sheetOptions.find(([id])=>id!==sheet)?.[0]??'';
    const by=select(label('对比方式','Compare by'),[['rows',label('整行对比','Rows')],['cells',label('单元格对比','Cells')]]);
    const header=input(label('数据包含标题','Data has headers'),'','checkbox');
    const frequencies=input(label('显示重复次数','Show occurrence counts'),'','checkbox');
    const matchCase=input(label('区分大小写','Match case'),'','checkbox');
    const color=input(label('标记颜色','Color'),'#ed7d31','color');
    const keep=input(label('重复数据保留一条','Keep one copy'),'one','radio');
    const removeAll=input(label('重复数据全部删除','Remove all repeated values'),'none','radio');
    keep.name=removeAll.name='duplicates';keep.checked=true;
    const controls=element('div','sheet-local-body sheet-text-fields');
    const columns=element('fieldset');
    const rangeField=field(rangeInput.placeholder,rangeInput),otherField=field(otherInput.placeholder,otherInput);
    const dropdown=(control:HTMLSelectElement)=>field(control.getAttribute('aria-label')!,control);
    const firstField=dropdown(firstSheet),secondField=dropdown(otherSheet),method=dropdown(by);
    const descending=select(label('排名顺序','Rank order'),[['desc',label('降序','Descending')],['asc',label('升序','Ascending')]]);
    const target=select(label('输出位置','Destination'),[['new',label('新工作表','New sheet')],['current',label('当前工作表','Current sheet')]]);
    if(ranking)target.value='current';
    const destination=input(label('输出首格','Output cell'),sheetColumn(Math.min(initial.end.column+1,16384))+initial.start.row);
    const existing=new Set(sheets.map(s=>stringValue(s.name).toLowerCase()));
    let number=1;
    while(existing.has('sheet'+number))number++;
    const name=input(label('工作表名','Sheet name'),comparing?'Sheet'+number:freshSheet(sheets,title));
    const outputName=field(name.placeholder,name),outputCell=field(destination.placeholder,destination);
    if(comparing){
      controls.append(dropdown(scope),rangeField,otherField,firstField,secondField);
      options.append(controls,method,columns,option(header),option(matchCase));
    }
    if(ranking)options.append(dropdown(descending));
    if(op==='extractDuplicate')options.append(option(frequencies));
    if(op==='extractUnique')options.append(option(keep),option(removeAll));
    if(marking)options.append(field(color.placeholder,color));
    else options.append(dropdown(target),outputName,outputCell);
    const preview=element('table','sheet-range-preview');
    const status=element('div','muted');
    status.setAttribute('role','status');
    const cancel=button(tools.app.tr('cancel'),()=>tools.app.popups.closeAll());
    const confirm=button(tools.app.tr('confirm'),()=>tools.app.act(apply),undefined,'primary-button');
    const footer=element('div','sheet-range-footer');footer.append(cancel,confirm);
    const body=element('div','sheet-local-body');
    if(comparing){
      panel.style.inlineSize='min(730px,94vw)';
      body.style.gridTemplateColumns='repeat(auto-fit,minmax(min(285px,100%),1fr))';
    }
    const report=element('div','sheet-text-status');
    report.append(preview,status);
    body.append(options,report);
    panel.append(element('strong','',title),body,footer);

    type Block={id:string;bounds:NonNullable<ReturnType<typeof sheetRange>>;rows:Awaited<ReturnType<typeof source>>[]};
    const block=async(id:string,reference:string,whole:boolean):Promise<Block>=>{
      if(whole){
        const item=sheets.find(s=>s.id===id);
        const last=object(item?.usedCell);
        reference='A1:'+sheetColumn(Number(last.column??item?.maxColumn))+Number(last.row??item?.maxRow);
      }
      const bounds=sheetRange(reference);
      if(bounds?.sheet)id=stringValue(sheets.find(s=>stringValue(s.name).toLowerCase()===bounds.sheet!.toLowerCase())?.id);
      if(!id||!bounds)throw new Error(label('请输入有效的数据区域','Enter a valid range'));
      const {start,end}=bounds,width=end.column-start.column+1;
      const rows:Block['rows']=[];
      // AST clipboard projections contain at most 500 cells. Preserve row boundaries between pages.
      const page=Math.floor(500/width);
      if(!page||width*(end.row-start.row+1)>100000)throw new Error(label('请选择较小的连续区域','Choose a smaller continuous range'));
      for(let row=start.row;row<=end.row;row+=page){
        const address=sheetColumn(start.column)+row+':'+sheetColumn(end.column)+Math.min(end.row,row+page-1);
        const cells=await source(id,address);
        verify(selection);
        for(let i=0;i<cells.length;i+=width)rows.push(cells.slice(i,i+width));
      }
      return {id,bounds,rows};
    };
    let list:Block,other:Block|undefined,checks:HTMLInputElement[]=[];
    let ready=false,submitting=false,generation=0;
    const perCell=()=>!comparing||scope.value==='cells'||by.value==='cells';
    const analyze=()=>{
      const rows=(data:Block)=>{
        const items=data.rows.slice(header.checked?1:0);
        return perCell()?items.flatMap(row=>row.map(cell=>[cell])):items;
      };
      const inputRows=rows(list);
      if(ranking){
        const values=inputRows.map(row=>row[0]!.value);
        const numbers=values.filter((v):v is number=>typeof v==='number'&&Number.isFinite(v));
        const ranks=new Map<number,number>();
        numbers.sort((a,b)=>descending.value==='asc'?a-b:b-a).forEach((v,i)=>{if(!ranks.has(v))ranks.set(v,i+1)});
        return {values:values.map(v=>[v,typeof v==='number'?ranks.get(v)??null:null]),ranges:[] as string[]};
      }
      const indices=perCell()?[0]:checks.flatMap((c,i)=>c.checked?[i]:[]);
      const identity=(row:Block['rows'][number])=>{
        const values=indices.map(i=>row[i]!.value);
        if(values.every(v=>v===null||v===''))return;
        return JSON.stringify(values.map(v=>matchCase.checked?v:key(v)));
      };
      const counts=new Map<string,number>();
      for(const row of other?rows(other):inputRows){
        const id=identity(row);
        if(id!==undefined)counts.set(id,(counts.get(id)??0)+1);
      }
      const seen=new Set<string>(),values:Scalar[][]=[],ranges:string[]=[];
      for(const row of inputRows){
        const id=identity(row);
        if(id===undefined)continue;
        const n=counts.get(id)??0;
        const duplicate=other?n>0:n>1;
        const keepFirst=op==='extractUnique'&&!other&&keep.checked;
        if(op!=='count'&&!keepFirst&&duplicate===unique)continue;
        if(!marking&&seen.has(id))continue;
        seen.add(id);
        const result=row.map(cell=>cell.value);
        if(op==='count'||frequencies.checked)result.push(n);
        values.push(result);
        if(marking)ranges.push(row.length===1?row[0]!.ref:row[0]!.ref+':'+row.at(-1)!.ref);
      }
      return {values,ranges};
    };
    const paint=()=>{
      outputName.hidden=target.value!=='new';outputCell.hidden=target.value==='new';
      columns.hidden=perCell();method.hidden=scope.value==='cells';
      if(op==='extractUnique')keep.parentElement!.hidden=removeAll.parentElement!.hidden=!!other;
      const action=marking?label('确认标记','Mark'):comparing&&target.value==='new'?label('提取到新工作表','Extract to new sheet'):tools.app.tr('confirm');
      confirm.textContent=action;confirm.setAttribute('aria-label',action);
      if(!ready||submitting)return;
      const {values}=analyze();
      confirm.disabled=!values.length||ranking&&!values.some(r=>r[1]!=null);
      preview.replaceChildren(...values.slice(0,10).map(r=>{
        const tr=element('tr');
        tr.append(...r.slice(0,6).map(v=>element('td','',String(v??''))));
        if(marking)tr.style.backgroundColor=color.value;
        return tr;
      }));
      status.textContent=!perCell()&&!checks.some(c=>c.checked)?label('请至少选择一列','Select a column'):
        label('共 '+values.length+' 项，预览前 10 项',values.length+' items. First 10 shown.');
    };
    async function refresh(){
      const version=++generation;
      const whole=scope.value==='sheet'||scope.value==='sheets',pair=scope.value==='ranges'||scope.value==='sheets';
      rangeField.hidden=whole;otherField.hidden=whole||!pair;
      firstField.hidden=!whole;secondField.hidden=!whole||!pair;
      confirm.disabled=true;ready=false;
      preview.replaceChildren();columns.replaceChildren();
      status.textContent=label('正在读取数据…','Reading data…');
      try{
        if(whole&&pair&&(!otherSheet.value||otherSheet.value===firstSheet.value))
          throw new Error(label('请选择两个不同的工作表','Select two different worksheets'));
        const primary=await block(whole?firstSheet.value:sheet,rangeInput.value,whole);
        const secondary=pair?await block(whole?otherSheet.value:sheet,otherInput.value,whole):undefined;
        if(version!==generation)return;
        if(secondary&&primary.rows[0]!.length!==secondary.rows[0]!.length)
          throw new Error(label('两个区域的列数应相同','Both ranges must have the same number of columns'));
        list=primary;other=secondary;
        columns.append(element('legend','',label('请选择整行对比的列','Compare these columns')));
        checks=primary.rows[0]!.map(({value},i)=>{
          const column=sheetColumn(primary.bounds.start.column+i);
          const control=input(String(value??'')+' ('+label(column+'列','Column '+column)+')',column,'checkbox');
          control.checked=true;
          columns.append(option(control));
          return control;
        });
        ready=true;
        paint();
      }catch(error){
        if(version===generation)status.textContent=error instanceof Error?error.message:String(error);
      }
    }
    async function apply(){
      if(!ready||confirm.disabled||submitting)return;
      verify(selection);
      const commands:Fields[]=[];
      const {values,ranges}=analyze();
      if(marking){
        const style={fill:{pattern:'solid',foreground:{kind:'rgb',rgb:'FF'+color.value.slice(1).toUpperCase()}}};
        // Coalesce adjacent rows so a long run of matches remains one undoable format change.
        let previous:ReturnType<typeof sheetRange>;
        for(const ref of ranges){
          const area=sheetRange(ref)!;
          if(previous&&previous.end.row+1===area.start.row&&previous.start.column===area.start.column&&previous.end.column===area.end.column){
            previous.end=area.end;
            commands.at(-1)!.range=sheetColumn(previous.start.column)+previous.start.row+':'+sheetColumn(area.end.column)+area.end.row;
          }else{
            commands.push({kind:'sheet.setRangeStyle',sheetId:list.id,range:ref,style});
            previous=area;
          }
        }
      }else{
        if(ranking)for(const row of values)row.shift();
        if(op==='count')values.unshift([label('数据','Value'),label('次数','Count')]);
        if(header.checked){
          const titles=perCell()?[list.rows[0]![0]!.value]:list.rows[0]!.map(c=>c.value);
          if(frequencies.checked)titles.push(label('重复次数','Count'));
          values.unshift(titles);
        }
        const create=target.value==='new',titleName=name.value.trim();
        const start=create?'A1':destination.value.trim().toUpperCase();
        const at=sheetAddress(start);
        if(!at||at.row+values.length-1>1048576||at.column+values[0]!.length-1>16384)
          throw new Error(label('请输入有效的输出首格','Choose a valid output cell'));
        if(!create&&[list,other].some(data=>data&&data.id===sheet&&at.column<=data.bounds.end.column&&at.row<=data.bounds.end.row&&
          at.row+values.length>data.bounds.start.row&&at.column+values[0]!.length>data.bounds.start.column))
          throw new Error(label('请将结果放在源区域之外','Choose an output outside the source range'));
        if(create){
          if(!titleName||existing.has(titleName.toLowerCase()))throw new Error(label('请输入未使用的工作表名','Enter an unused sheet name'));
          commands.push({kind:'workbook.addSheet',name:titleName});
        }
        commands.push({kind:'sheet.setRange',sheet:create?book.nextSheetId:sheet,startCell:start,values});
        if(create&&op==='count'&&values.length>1){
          const prefix="'"+titleName.replaceAll("'","''")+"'!";
          commands.push({kind:'sheet.addChart',sheetId:book.nextSheetId,name:title,title,chartType:'pie',
            categoriesFormula:prefix+'$A$2:$A$'+values.length,valuesFormula:prefix+'$B$2:$B$'+values.length,
            seriesName:label('次数','Count'),anchor:{kind:'oneCell',from:{row:2,column:4},width:320,height:210}});
        }
      }
      submitting=true;confirm.disabled=true;
      try{
        await read({view:'sheet-organization',expected:book.expected});
        if(!panel.isConnected)return;
        verify(selection);
        if(commands.length>1000)throw new Error(label('匹配区域超过 1000 段，请分次标记','Over 1,000 matches. Mark a smaller selection.'));
        await batch(commands);
        if(panel.isConnected)tools.app.popups.closeAll();
      }finally{ submitting=false;paint() }
    }
    const snapshot=await read({view:'sheet-organization'});
    const book=object(snapshot.content??snapshot);
    verify(selection);
    controls.oninput=event=>{event.stopPropagation();confirm.disabled=true;ready=false;generation++};
    controls.onchange=()=>void refresh();
    otherInput.placeholder=label('如 Sheet2!A2:A10','e.g. Sheet2!A2:A10');
    options.oninput=paint;
    await refresh();
    tools.app.popups.open(anchor,panel);
  };
  const compare=(more:MenuAction)=>{
    const menu=tools.action(['数据对比','Compare data'],'columns-2',a=>tools.app.popups.menu(a,[
      ...([['markDuplicate','标记重复数据','Mark duplicates'],['extractDuplicate','提取重复数据','Extract duplicates'],
        ['markUnique','标记唯一数据','Mark unique values'],['extractUnique','提取唯一数据','Extract unique values']] as const)
        .map(([id,zh,en])=>({label:label(zh,en),run:()=>tools.app.act(()=>compute(a,id))})),more,
    ]));
    return menu;
  };
  function convertChinese(traditional:boolean){
    const service=window.mokrew?.convertChinese;
    return tools.action(traditional?['简转繁','Traditional Chinese']:['繁转简','Simplified Chinese'],'languages',()=>tools.app.act(async()=>{
      if(!service)return;
      const selection=active();
      const commands:Fields[]=[];
      let after=0;
      do {
        const page=await read({view:'selection-spelling',sheet:selection.sheet,ranges:selection.ranges??[selection.range],after});
        const plain=records(page.cells).filter(c=>c.writable);
        if(plain.length){
          const values=await service(plain.map(c=>stringValue(c.text)),traditional);
          plain.forEach((c,index)=>{
            if(c.text!==values[index])commands.push({kind:'sheet.setTypedCell',sheetId:selection.sheet,cell:c.cell,
              content:{kind:'inlineString',value:{kind:'plain',text:values[index]}}});
          });
        }
        after=Number(page.next??0);
      }while(after);
      verify(selection);
      await batch(commands);
    }),{disabled:!service||!selected()});
  }
  function advanced(anchor:HTMLElement,reference:string,tableId:unknown,prior:Fields[]){
    const selection=active(),sheetId=selection.sheet;
    tools.app.form(anchor,[
      {id:'list',label:label('列表区域','List range'),value:reference},
      {id:'condition',label:label('条件区域','Criteria range')},
      {id:'out',label:label('复制到（留空就地筛选）','Copy to (blank for in-place)')},
      {id:'unique',label:label('仅唯一记录','Unique records only'),value:'no',options:[{value:'no',label:label('否','No')},{value:'yes',label:label('是','Yes')}]},
    ],async values=>{
      const matrix=async(ref:string)=>{
        const area=sheetRange(ref);
        if(!area||area.end.row===area.start.row)throw new Error(label('区域应包含标题和数据','Include headers and data'));
        const entries=await source(sheetId,ref);
        const byRef=new Map(entries.map(v=>[v.ref,v.value]));
        return Array.from({length:area.end.row-area.start.row+1},(_,r)=>
          Array.from({length:area.end.column-area.start.column+1},(_,c)=>byRef.get(sheetColumn(area.start.column+c)+(area.start.row+r))??null));
      };
      const list=values.list!.trim(),bounds=sheetRange(list)!;
      const [header,...rows]=await matrix(list);
      const [tests,...criteria]=values.condition?.trim()?await matrix(values.condition.trim()):[[]];
      const indexes=tests!.map(h=>header!.indexOf(h));
      if(indexes.includes(-1))throw new Error(label('条件标题与列表列名不匹配','A criteria header does not match the list'));
      const match=(v:Scalar,condition:Scalar)=>{
        if(condition===null||condition==='')return true;
        const [,op='',term='']=/^(<>|>=|<=|=|>|<)?(.*)$/su.exec(String(condition))!;
        const a=String(v??'').toLocaleLowerCase(),b=term.toLocaleLowerCase();
        const d=b!==''&&a!==''&&Number.isFinite(Number(b))&&Number.isFinite(Number(a))?Number(a)-Number(b):a.localeCompare(b);
        if(!op&&typeof condition==='string')return a.startsWith(b);
        return op==='<'?d<0:op==='>'?d>0:op==='<='?d<=0:op==='>='?d>=0:op==='<>'?d!==0:d===0;
      };
      const seen=new Set<string>();
      const selected=rows.map(row=>{
        if(criteria.length&&!criteria.some(line=>line.every((v,i)=>match(row[indexes[i]!]??null,v))))return false;
        const id=JSON.stringify(row);
        if(values.unique==='yes'&&seen.has(id))return false;
        seen.add(id);return true;
      });
      const keep=rows.filter((_,i)=>selected[i]);
      verify(selection);
      if(values.out?.trim()){
        const to=sheetAddress(values.out.trim().toUpperCase());
        if(!to||to.column<=bounds.end.column&&to.row<=bounds.end.row&&to.column+header!.length>bounds.start.column&&to.row+keep.length>=bounds.start.row)
          throw new Error(label('请在列表外选择目标','Choose a destination outside the list'));
        const area=sheetColumn(to.column)+to.row+':'+sheetColumn(to.column+header!.length-1)+(to.row+keep.length);
        const occupied=records(object((await read({view:'foreign-clipboard',sheet:sheetId,range:area})).content).cells);
        if(occupied.some(c=>scalar(c)!==null&&scalar(c)!==''||c.formula))throw new Error(label('目标区域已有数据','The destination is occupied'));
        verify(selection);
        await batch([{kind:'sheet.setRange',sheet:sheetId,startCell:values.out.trim().toUpperCase(),values:[header,...keep]}]);
        return;
      }
      // Express an in-place result as an ordinary native filter only if a column separates the selected rows exactly.
      const columnId=[...new Set([...indexes,...header!.map((_,i)=>i)])].find(i=>{
        const kept=new Set(keep.map(r=>String(r[i]??'')));
        return rows.every((r,n)=>kept.has(String(r[i]??''))===selected[n]);
      });
      if(columnId===undefined||!keep.length)throw new Error(label('此筛选结果无法用单列筛选表示，请指定复制位置。','Choose a copy destination for this result.'));
      const accepted=[...new Set(keep.map(r=>String(r[columnId]??'')))];
      if(tableId&&list!==reference)throw new Error(label('请保留表格完整范围','Use the entire table range'));
      await batch([...prior,{kind:'sheet.setAutoFilterColumn',sheetId,reference:list,columnId,...(tableId?{tableId}:{}),
        criteria:{kind:'values',values:accepted.filter(Boolean),blank:accepted.includes('')}}]);
    });
  }
  return {clear,remove,compute,compare,toLinks,convertChinese,advanced,textMenus,fillTools,active,batch};
}

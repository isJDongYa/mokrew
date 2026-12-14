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
    if(target.sheet!==selection.sheet||target.range!==selection.range||target.cell!==selection.cell)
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
  const clear=(locked:boolean)=>tools.menu(['清除','Clear'],'eraser',([
    ['all','全部清除','Clear all'],['contents','清除内容','Clear contents'],['styles','清除格式','Clear formatting'],
    ['validation','清除数据验证','Clear validation'],['notes','清除批注和备注','Clear comments and notes'],['hyperlinks','清除超链接','Clear hyperlinks'],
  ] as const).map(([id,zh,en])=>({label:label(zh,en),disabled:locked&&id!=='contents',run:()=>remove(id)})));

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
    const selection=active(),sheet=selection.sheet,range=selection.range;
    const bounds=sheetRange(range);
    if(!bounds||(selection.ranges?.length??1)>1)throw new Error(label('请选择连续区域','Choose a continuous range'));
    const items=await source(sheet,range);
    verify(selection);
    const counts=new Map<string,number>();
    const distinct=new Map<string,Scalar>();
    for(const {value} of items){
      if(value==null||value==='')continue;
      const id=key(value);
      counts.set(id,(counts.get(id)??0)+1);distinct.set(id,value);
    }
    const names:Record<Operation,Caption>={
      rank:['计算并录入排名','Calculate ranks'],count:['重复项统计','Duplicate counts'],
      markDuplicate:['标记重复数据','Mark duplicates'],markUnique:['标记唯一数据','Mark unique values'],
      extractDuplicate:['提取重复数据','Extract duplicates'],extractUnique:['提取唯一数据','Extract unique values'],
    };
    const title=tools.label(names[op]);
    const marking=op.startsWith('mark'),unique=op.endsWith('Unique'),ranking=op==='rank';
    const panel=element('div','menu form-popover sheet-range-analysis');
    panel.setAttribute('role','dialog');panel.setAttribute('aria-label',title);
    const options=element('div','sheet-range-fields');
    const color=input(label('标记颜色','Color'),'#ffcc80','color');
    const keep=input(label('重复数据保留一条','Keep one copy'),'','checkbox');keep.checked=true;
    const descending=element('select');
    descending.setAttribute('aria-label',label('排名顺序','Rank order'));
    descending.append(new Option(label('降序','Descending'),'desc'),new Option(label('升序','Ascending'),'asc'));
    const target=element('select');
    target.setAttribute('aria-label',label('输出位置','Destination'));
    target.append(new Option(label('新工作表','New sheet'),'new'),new Option(label('当前工作表','Current sheet'),'current'));
    if(ranking)target.value='current';
    const destination=input(label('输出首格','Output cell'),sheetColumn(Math.min(bounds.end.column+1,16384))+bounds.start.row);
    const name=input(label('工作表名','Sheet name'),freshSheet(sheets,title));
    const outputName=field(name.getAttribute('aria-label')!,name);
    const outputCell=field(destination.getAttribute('aria-label')!,destination);
    if(ranking)options.append(field(label('排名顺序','Rank order'),descending));
    if(op==='extractUnique')options.append(field(label('重复数据保留一条','Keep one copy'),keep));
    if(marking)options.append(field(label('标记颜色','Color'),color));
    else options.append(field(label('输出位置','Destination'),target),outputName,outputCell);
    const preview=element('table','sheet-range-preview');
    const status=element('div','muted');
    const cancel=button(tools.app.tr('cancel'),()=>tools.app.popups.closeAll());
    const confirm=button(tools.app.tr('confirm'),()=>tools.app.act(apply),undefined,'primary-button');
    const footer=element('div','sheet-range-footer');footer.append(cancel,confirm);
    panel.append(element('strong','',title+' · '+range),options,preview,status,footer);
    const rows=()=>{
      if(ranking){
        const numbers=items.map(c=>c.value).filter((v):v is number=>typeof v==='number'&&Number.isFinite(v));
        const ranks=new Map<number,number>();
        numbers.sort((a,b)=>descending.value==='asc'?a-b:b-a).forEach((v,i)=>{if(!ranks.has(v))ranks.set(v,i+1)});
        return items.map(({value})=>[value,typeof value==='number'?ranks.get(value)??null:null]);
      }
      return [...distinct].flatMap(([id,v])=>{
        const n=counts.get(id)!;
        if(op==='count')return [[v,n]];
        return (unique?n===1||op==='extractUnique'&&keep.checked:n>1)?[[v]]:[];
      });
    };
    const paint=()=>{
      outputName.hidden=target.value!=='new';outputCell.hidden=target.value==='new';
      const all=rows();
      confirm.disabled=!all.length||ranking&&!all.some(r=>r[1]!=null);
      preview.replaceChildren(...all.slice(0,10).map(r=>{
        const tr=element('tr');
        tr.append(...r.map(v=>element('td','',String(v??''))));
        if(marking)tr.style.backgroundColor=color.value;
        return tr;
      }));
      status.textContent=label('共 '+all.length+' 项，预览前 10 项',all.length+' items. First 10 shown.');
    };
    async function apply(){
      if(!bounds)return;
      verify(selection);
      const commands:Fields[]=[];
      if(marking){
        for(const {ref,value} of items)if(value!=null&&value!==''&&((counts.get(key(value))===1)===unique)){
          commands.push({kind:'sheet.setRangeStyle',sheetId:sheet,range:ref,style:{fill:{pattern:'solid',foreground:{kind:'rgb',rgb:'FF'+color.value.slice(1).toUpperCase()}}}});
        }
      }else{
        const values=rows().map(r=>ranking?[r[1]]:r);
        if(op==='count')values.unshift([label('数据','Value'),label('次数','Count')]);
        const create=target.value==='new';
        const next='workbook:sheet:'+(Math.max(0,...sheets.map(s=>Number(stringValue(s.id).split(':').at(-1))||0))+1);
        const to=create?next:sheet;
        const start=create?'A1':destination.value.trim().toUpperCase();
        const at=sheetAddress(start);
        if(!at)throw new Error(label('请输入有效的输出首格','Choose a valid output cell'));
        if(!create&&at.column<=bounds.end.column&&at.row<=bounds.end.row&&at.row+values.length>bounds.start.row&&at.column+values[0]!.length>bounds.start.column)
          throw new Error(label('请将结果放在源区域之外','Choose an output outside the source range'));
        if(create)commands.push({kind:'workbook.addSheet',name:name.value.trim()});

        commands.push({kind:'sheet.setRange',sheet:to,startCell:start,values});
        if(create&&op==='count'&&values.length>1){
          const prefix="'"+name.value.trim().replaceAll("'","''")+"'!";
          commands.push({kind:'sheet.addChart',sheetId:to,name:title,title,chartType:'pie',
            categoriesFormula:prefix+'$A$2:$A$'+values.length,valuesFormula:prefix+'$B$2:$B$'+values.length,
            seriesName:label('次数','Count'),anchor:{kind:'oneCell',from:{row:2,column:4},width:320,height:210}});
        }
      }
      await batch(commands);
      if(panel.isConnected)tools.app.popups.closeAll();
    }
    options.oninput=paint;paint();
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
  return {clear,remove,compute,compare,toLinks,convertChinese,advanced};
}

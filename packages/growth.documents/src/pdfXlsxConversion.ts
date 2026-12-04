import {randomUUID} from 'node:crypto';
import type {DocumentEngine,OpenDocument} from '@mokrew/contracts/document-engine';

type Fields=Record<string,unknown>;
type Item=Fields&{text:string;x:number;y:number;width:number;height:number;readingLine?:number;structureElementId?:string};
type CellValue=string|number|null;
type Table={page:number;values:CellValue[][];merges:string[];headers:string[]};
const obj=(value:unknown):Fields=>value && typeof value==='object' && !Array.isArray(value)?value as Fields:{};
const list=(value:unknown):Fields[]=>Array.isArray(value)?value.map(obj):[];
const str=(value:unknown):string=>typeof value==='string'?value:'';
const num=(value:unknown):number=>typeof value==='number'?value:0;
const items=(page:Fields)=>list(page.textItems).filter(item=>str(item.text)) as Item[];
const book=(id:string,name:string,bytes:Uint8Array):OpenDocument=>({id,name,bytes,history:[],cursor:0,cleanCursor:0});

function cellText(items:Item[]) {
  let output='';
  let previous:Item|undefined;
  for(const item of items) {
    if(previous && !/\s$/u.test(output) && !/^\s/u.test(item.text)) {
      const changedLine=Math.abs(previous.y-item.y)>Math.max(2,Math.min(previous.height,item.height)*.55);
      if(changedLine) output+='\n';
      else if(item.x-(previous.x+previous.width)>Math.max(1,previous.height*.18)) output+=' ';
    }
    output+=item.text;
    previous=item;
  }
  return output.trim();
}

function cellValue(text:string):CellValue {
  if(!text) return null;
  if(/^-?(?:0|[1-9]\d*)(?:\.\d*[1-9])?$/u.test(text) && text!=='-0'
      && text.replace(/\D/g,'').length<=15) return Number(text);
  return text;
}

function address(r:number,c:number) {
  let column='';
  for(let number=c+1;number>0;number=Math.floor((number-1)/26)) {
    column=String.fromCharCode(65+(number-1)%26)+column;
  }
  return column+(r+1);
}

function semanticTables(elements:Fields[],input:{page:number;data:Fields}[],classes:Fields[],taggedCells:Set<Item>):Table[] {
  const children=new Map<string,Fields[]>();
  for(const element of elements) {
    const parent=str(element.treeParentId);
    const group=children.get(parent)??[];
    group.push(element);
    children.set(parent,group);
  }
  const text=new Map<string,{page:number;item:Item}[]>();
  for(const {page,data} of input) for(const item of items(data)) {
    if(!item.structureElementId) continue;
    const entries=text.get(item.structureElementId)??[];
    entries.push({page,item});
    text.set(item.structureElementId,entries);
  }
  const role=(element:Fields)=>str(obj(element.effectiveRole).role)||str(element.type);
  const rows=(element:Fields):Fields[]=>role(element)==='TR'?[element]:
    (children.get(str(element.id))??[]).filter(child=>['TR','THead','TBody','TFoot'].includes(role(child))).flatMap(rows);
  const descend=(element:Fields):{page:number;item:Item}[]=>[
    ...(text.get(str(element.id))??[]),...(children.get(str(element.id))??[]).filter(child=>role(child)!=='Table').flatMap(descend)];
  const span=(cell:Fields,key:string)=> {
    const inherited=Array.isArray(cell.classes)?cell.classes.flatMap(name=>
      list(classes.find(attribute=>attribute.className===name)?.attributes)):[];
    const attributes=[...inherited,...list(cell.attributes)].filter(attr=>attr.owner==='Table');
    const value=num(obj(attributes.findLast(attr=>Object.hasOwn(obj(attr.values),key))?.values)[key]);
    return Number.isSafeInteger(value)&&value>=1&&value<=128?value:1;
  };
  return elements.filter(element=>role(element)==='Table').flatMap(element=>{
    const values:CellValue[][]=[];
    const merges:string[]=[];
    const headers:string[]=[];
    const occupied=new Set<number>();
    let page=0,width=0;
    const cells=rows(element).map(row=>(children.get(str(row.id))??[])
      .filter(cell=>['TH','TD'].includes(role(cell))).map(cell=>({cell,entries:descend(cell)})))
      .filter(row=>row.some(({entries})=>entries.length));

    for(const [r,row] of cells.entries()) {
      if(r>=500) throw new RangeError('表格太大，请缩小转换范围。');
      values.push([]);
      let c=0;
      for(const {cell,entries} of row) {
        const high=Math.min(span(cell,'RowSpan'),cells.length-r);
        const wide=span(cell,'ColSpan');
        const columns=Array.from({length:wide},(_,i)=>i);
        while(c+wide<=128 && columns.some(i=>occupied.has(r*128+c+i))) c++;
        if(c+wide>128) throw new RangeError('表格太宽，请缩小转换范围。');
        entries.forEach(({item})=>taggedCells.add(item));
        if(entries[0] && !page) page=entries[0].page;
        values[r]![c]=cellValue(str(cell.actualText)||cellText(entries.map(({item})=>item)));
        if(role(cell)==='TH') headers.push(address(r,c));
        if(high>1 || wide>1) merges.push(address(r,c)+':'+address(r+high-1,c+wide-1));
        for(let y=r;y<r+high;y++) for(let x=c;x<c+wide;x++) occupied.add(y*128+x);
        c+=wide;
        width=Math.max(width,c);
      }
    }
    if(!page || !width) return [];
    return [{page,merges,headers,values:values.map(row=>Array.from({length:width},(_,i)=>row[i]??null))}];
  });
}

type Stroke={cross:number;start:number;end:number};
type Point=[number,number];
type Matrix=[number,number,number,number,number,number];
const identity:Matrix=[1,0,0,1,0,0];
function apply(matrix:Matrix,x:number,y:number):Point {
  const [a,b,c,d,e,f]=matrix;
  return [a*x+c*y+e,b*x+d*y+f];
}
function gridStrokes(data:Fields) {
  const horizontal:Stroke[]=[],vertical:Stroke[]=[];
  let matrix=identity;
  const stack:Matrix[]=[];
  let pending:[Point,Point][]=[];
  let previous:Point|undefined,start:Point|undefined;
  const clear=()=>{pending=[];previous=undefined;start=undefined;};
  const point=(x:unknown,y:unknown)=>apply(matrix,num(x),num(y));
  for(const op of list(data.renderOps)) {
    switch(op.type) {
      case 'save': stack.push(matrix); break;
      case 'restore': matrix=stack.pop()??identity; break;
      case 'transform': {
        const [a,b,c,d,e,f]=op.matrix as Matrix;
        const [p,q,r,s]=matrix;
        matrix=[p*a+r*b,q*a+s*b,p*c+r*d,q*c+s*d,...apply(matrix,e,f)];
        break;
      }
      case 'beginPath': clear(); break;
      case 'moveTo': previous=start=point(op.x,op.y); break;
      case 'lineTo': {
        const next=point(op.x,op.y);
        if(previous) pending.push([previous,next]);
        previous=next;
        break;
      }
      case 'curveTo': previous=point(op.x3,op.y3); break;
      case 'closePath': if(previous && start) pending.push([previous,start]); break;
      case 'rectangle': {
        const x=num(op.x),y=num(op.y),right=x+num(op.width),top=y+num(op.height);
        const corners=[point(x,y),point(right,y),point(right,top),point(x,top)];
        corners.forEach((corner,i)=>pending.push([corner,corners[(i+1)%4]!]));
        break;
      }
      case 'stroke':
      case 'fillStroke':
        for(const [[x,y],[endX,endY]] of pending) {
          if(Math.abs(endY-y)<=.6 && Math.abs(endX-x)>=8) horizontal.push({cross:y,start:Math.min(x,endX),end:Math.max(x,endX)});
          if(Math.abs(endX-x)<=.6 && Math.abs(endY-y)>=8) vertical.push({cross:x,start:Math.min(y,endY),end:Math.max(y,endY)});
        }
        clear();
        break;
      case 'fill':
      case 'endPath': clear(); break;
    }
  }
  return {horizontal,vertical};
}

function ruledTables(page:number,data:Fields,taggedCells:Set<Item>):Table[] {
  const {horizontal,vertical}=gridStrokes(data);
  // A complete grid requires at least two rows and columns and seeks an outer
  // rectangle. Isolated underline, paragraph alignment and diagrams don't count.
  if(horizontal.length>512 || vertical.length>512) return [];
  const candidates:{bounds:[number,number,number,number];table:Table}[]=[];
  const text=items(data).filter(item=>!taggedCells.has(item) && item.text.trim());
  for(const edge of horizontal.sort((a,b)=>b.cross-a.cross)) {
    const xs=[...new Set(vertical.filter(line=>line.cross>=edge.start-.6 && line.cross<=edge.end+.6
        && edge.cross>=line.start-.6 && edge.cross<=line.end+.6)
      .map(line=>Math.round(line.cross*2)/2))].sort((a,b)=>a-b);
    if(xs.length<3 || xs.length>65 || Math.abs(xs[0]!-edge.start)>.8 || Math.abs(xs.at(-1)!-edge.end)>.8) continue;
    const ys=[...new Set(horizontal.filter(line=>line.cross<=edge.cross+.6 && Math.abs(line.start-edge.start)<=.8
      && Math.abs(line.end-edge.end)<=.8).map(line=>Math.round(line.cross*2)/2))].sort((a,b)=>b-a);
    if(ys.length<3 || ys.length>501 || Math.abs(ys[0]!-edge.cross)>.8 || xs.some(x=>!vertical.some(line=>
      Math.abs(line.cross-x)<=.6 && line.start<=ys.at(-1)!+.8 && line.end>=ys[0]!-.8))) continue;
    const bounds:[number,number,number,number]=[xs[0]!,xs.at(-1)!,ys[0]!,ys.at(-1)!];
    if(candidates.some(({bounds:[left,right,top,bottom]})=>
      left<=bounds[0] && right>=bounds[1] && top>=bounds[2] && bottom<=bounds[3])) continue;
    const grid=Array.from({length:ys.length-1},()=>Array.from({length:xs.length-1},():Item[]=>[]));
    for(const item of text) {
      const x=item.x+Math.max(0,item.width)*.5,y=item.y+Math.max(0,item.height)*.25;
      const r=ys.findIndex((top,i)=>i+1<ys.length&&y<top&&y>ys[i+1]!);
      const c=xs.findIndex((left,i)=>i+1<xs.length&&x>left&&x<xs[i+1]!);
      if(r>=0&&c>=0) grid[r]![c]!.push(item);
    }
    const values=grid.map(row=>row.map(cell=>cellValue(cellText(cell))));
    if(values.filter(row=>row.filter(value=>value!==null).length>=2).length<2) continue;
    candidates.push({bounds,table:{page,values,merges:[],headers:[]}});
  }
  return candidates.map(({table})=>table);
}

export async function convertPdfToXlsx(source:DocumentEngine,id:string,target:DocumentEngine,blank:Uint8Array,
  filename:string,pages:number[],signal:AbortSignal) {
  const full=obj(await source.project(id,{view:'workbench',pageLimit:0},signal));
  if(!pages.length||pages.length>80||pages.some(page=>!Number.isSafeInteger(page)||page<1||page>num(full.pageCount))) {
    throw new RangeError('请选择 1 至 80 个有效 PDF 页码。');
  }
  const input:{page:number;data:Fields}[]=[];
  for(const page of pages) {
    signal.throwIfAborted();
    const data=list(obj(await source.project(id,{view:'workbench',page,pageOffset:page-1,pageLimit:1},signal)).pages)[0];
    if(data) input.push({page,data});
  }
  const logical=obj(full.logicalStructure);
  const taggedCells=new Set<Item>();
  const tables=[...semanticTables(list(logical.elements),input,list(logical.classMap),taggedCells),
    ...input.flatMap(({page,data})=>ruledTables(page,data,taggedCells))].sort((a,b)=>pages.indexOf(a.page)-pages.indexOf(b.page));
  if(!tables.length) throw new Error('所选 PDF 页面中没有可转换的标签表格或带完整边框的文本表格。');
  if(tables.length>40||tables.reduce((sum,{values})=>sum+values.length*values[0]!.length,0)>50_000) {
    throw new RangeError('请选择更少的 PDF 表格或页码。');
  }
  const edit=randomUUID(),reopened=randomUUID();
  const sheets=async(id:string)=>list(obj(obj(await target.project(id,{view:'workbench'},signal)).workbook).sheets);
  await target.open(book(edit,filename,blank));
  try {
    const initial=str((await sheets(edit))[0]?.id);
    const names=tables.map(({page},i)=>'Table '+(i+1)+' · p'+page);
    target.apply(edit,{kind:'workbook.renameSheet',sheetId:initial,name:names[0]});
    names.slice(1).forEach(name=>target.apply(edit,{kind:'workbook.addSheet',name}));
    const targets=await sheets(edit);
    for(const [i,table] of tables.entries()) {
      signal.throwIfAborted();
      const sheet=str(targets[i]?.id);
      target.apply(edit,{kind:'sheet.setRange',sheet,startCell:'A1',values:table.values});
      for(const range of table.merges) target.apply(edit,{kind:'sheet.mergeCells',sheetId:sheet,range});
      for(const range of table.headers) target.apply(edit,{kind:'sheet.setRangeStyle',sheetId:sheet,range,style:{font:{bold:true}}});
    }
    const bytes=await target.serialize(edit,false);
    await target.open(book(reopened,filename,bytes));
    try {
      const projected=await sheets(reopened);
      const worksheets=[];
      for(const [i,table] of tables.entries()) {
        const sheet=projected[i]!;
        const rows=table.values.length,columns=table.values[0]!.length;
        const grid=obj(await target.project(reopened,{view:'grid',sheet:sheet.id,rowStart:1,columnStart:1,rowCount:rows,columnCount:columns},signal));
        worksheets.push({name:str(sheet.name),page:table.page,rows,columns,
          merges:list(sheet.merges),data:list(grid.rows).flatMap(row=>list(row.cells).map(cell=>({
            row:num(cell.row),column:num(cell.column),
            value:cell.textKind==='number'?Number(cell.rawValue??cell.value):cell.rawValue??cell.value,bold:obj(cell.style).fontWeight===700})))});
      }
      return {filename,bytes,worksheets};
    } finally { target.close(reopened); }
  } finally { target.close(edit); }
}

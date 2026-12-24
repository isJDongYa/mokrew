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
import { object as obj, records as list, itemAt, isList } from '@mokrew/contracts/field-values';
import { isBox, isMatrix } from '@mokrew/contracts/pdf-values';
import {randomUUID} from 'node:crypto';
import type {DocumentEngine,OpenDocument} from '@mokrew/contracts/document-engine';

type Fields=Record<string,unknown>;
type Region={page:number;kind:string;reason:string;rect?:unknown;id?:unknown};
type Source={page:number;block:Fields;spans:Map<string,Fields>};
const str=(value:unknown):string=>typeof value==='string'?value:'';
const num=(value:unknown):number=>typeof value==='number'?value:0;
const open=(id:string,name:string,bytes:Uint8Array):OpenDocument=>({id,name,bytes,history:[],cursor:0,cleanCursor:0});
const key=(item:Fields)=>{
  const selection=obj(item.selection);
  return selection.nodeId?[selection.nodeId,selection.textOperandIndex,selection.start,selection.end].join('/'):'';
};
const clean=(text:string)=>text.replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/gu,'');
const level=(block:Fields)=>num(block.headingLevel)||(['H','Title'].includes(str(block.role))?1:0);

function styledRuns({block,spans}:Source) {
  const parts=list(block.parts),text=str(block.text);
  const runs=parts.map((part,index)=>{
    const span=spans.get(key(part));
    const family=str(span?.fontName).replace(/^[A-Z]{6}\+/u,'');
    const style=obj(part.style);
    const color=isList(style.color)&&style.color.length===3?'#'+style.color.map(c=>
      Math.round(Math.max(0,Math.min(1,num(c)))*255).toString(16).padStart(2,'0')).join(''):undefined;
    const size=num(style.fontSize);
    const start=index===0?0:num(part.groupStart);
    const end=index<parts.length-1?num(parts[index+1]?.groupStart):text.length;
    return {text:clean(text.slice(start,end)),...(size?{fontSize:Math.max(1,Math.min(200,Math.round(size*2)/2))}:{}),
      ...(color?{color}:{}),...(family?{fontFamily:family.replace(/[-,](Bold|Italic|Oblique|Regular).*$/iu,'').slice(0,80)}:{}),
      ...(/bold|black/iu.test(family)||block.role==='TH'?{bold:true}:{}),...(/italic|oblique/iu.test(family)?{italic:true}:{})};
  }).filter(r=>r.text);
  return runs.length&&runs.map(r=>r.text).join('')===clean(text)?runs:[{text:clean(text)}];
}

function runningStories(data:Fields[]){
  const stories:{kind:string;text:string;story:string;pageNumber?:string}[]=[];
  if(data.length<2)return stories;
  for(const kind of ['header','footer','page-number']){
    const matches=data.map(p=>list(p.paragraphs).filter(b=>obj(b.region).kind===kind));
    if(matches.some(group=>group.length!==1))continue;
    const lines=matches.map(group=>str(group[0]?.text));
    if(kind==='page-number'){
      // A Word page field follows reflow. Never treat an arbitrary printed folio as an automatic counter.
      if(stories.some(item=>item.story==='footer'))continue;
      if(lines.every((line,i)=>line==='Page '+(i+1)+' of '+data.length))
        stories.push({kind,story:'footer',text:'Page ',pageNumber:'pageOfPages'});
      else if(lines.every((line,i)=>line===String(i+1)))stories.push({kind,story:'footer',text:'',pageNumber:'page'});
    }else if(lines.every(line=>!!line&&line===lines[0]))stories.push({kind,story:kind,text:itemAt(lines, 0)});
  }
  return stories;
}

type Rule={left:number;right:number;y:number};
type Surface={sx:number;sy:number;x:number;y:number;visible:boolean};
type InferredTable={page:number;rows:number;columns:number;empty:number};

// Some document printers paint each table rule as adjacent narrow fills,
// one per column. Follow the page graphics state, never the text matrix.
function horizontalRules(paper:Fields){
  const segments:Rule[]=[];
  let state:Surface={sx:1,sy:1,x:0,y:0,visible:true};
  const stack:Surface[]=[];
  let path:Rule|undefined;
  let last='';
  for (const op of list(paper.renderOps)){
    const previous=last;
    last=str(op.type);
    if(op.type==='rectangle' && previous==='beginPath' && state.visible && [op.x,op.y,op.width,op.height].every(Number.isFinite)) {
      const left=state.x+state.sx*num(op.x),right=left+state.sx*num(op.width);
      const h=state.sy*num(op.height),y=state.y+state.sy*num(op.y)+h/2;
      if (left>=0 && right<=num(paper.width) && y>=0 && y<=num(paper.height) &&
          Math.abs(h)>0 && Math.abs(h)<=2 && right-left>=Math.max(12,8*Math.abs(h))) {
        path={left,right,y};
        continue;
      }
    } else if (op.type==='fill' && path) segments.push(path);
    else if (op.type==='save') stack.push({...state});
    else if (op.type==='restore'){
      const saved=stack.pop();
      if(!saved)return [];
      state=saved;
    } else if (op.type==='setGraphicsAlpha' && typeof op.fillAlpha==='number')state.visible=op.fillAlpha>0;
    else if (op.type==='transform'){
      const m=op.matrix;
      if (!isMatrix(m) || m[1]!==0 || m[2]!==0) state.sx=state.sy=0;
      else {
        state.x+=state.sx*m[4]; state.y+=state.sy*m[5];
        state.sx*=m[0]; state.sy*=m[3];
      }
    }
    path=undefined;
  }
  const rows:Rule[][]=[];
  for (const segment of segments.sort((a,b)=>b.y-a.y)){
    const prev=rows.at(-1);
    if (prev && Math.abs(itemAt(prev, 0).y-segment.y)<.4)prev.push(segment);
    else rows.push([segment]);
  }
  return rows.flatMap(row=>{
    if (row.length<2||row.length>63)return [];
    row.sort((a,b)=>a.left-b.left);
    if (row.some((part,i)=>i>0 && Math.abs(itemAt(row, i-1).right-part.left)>.5))return [];
    return [{y:itemAt(row, 0).y,edges:[itemAt(row, 0).left,...row.map(item=>item.right)]}];
  });
}

function ruledTable(page:number,content:Fields,paper:Fields,blocks:Fields[],reports:InferredTable[]):Fields[]{
  // Never overrule PDF structure, known cells or reported ambiguities.
  if (obj(content.readingOrder).source!=='geometry' || list(content.cells).length || list(content.tableWarnings).length ||
      num(obj(content.area).rotation)!==0) return [];
  const lines=horizontalRules(paper);
  if (lines.length!==3) return [];
  const top=itemAt(lines, 0),middle=itemAt(lines, 1),bottom=itemAt(lines, 2);
  const columns=top.edges.length-1;
  const header=top.y-middle.y,body=middle.y-bottom.y;
  if (header<6 || body<2*header || [middle,bottom].some(rule=>rule.edges.length!==top.edges.length ||
      rule.edges.some((x,i)=>Math.abs(x-itemAt(top.edges, i))>.5))) return [];
  const data:{block:Fields;y:number}[][]=Array.from({length:columns},()=>[]);
  const titles=new Map<number,Fields>();
  const seen=new Set<string>();
  for (const block of blocks){
    const parts=list(block.parts);
    if (!parts.length)return [];
    const rects=parts.map(p=>p.rect).filter((r):r is number[]=>isList(r)&&r.length===4&&r.every(Number.isFinite));
    if (rects.length!==parts.length)return [];
    let xMin=Infinity,xMax=-Infinity,yMin=Infinity,yMax=-Infinity;
    for (const rect of rects){
      xMin=Math.min(xMin,itemAt(rect, 0));xMax=Math.max(xMax,itemAt(rect, 2));
      yMin=Math.min(yMin,itemAt(rect, 1));yMax=Math.max(yMax,itemAt(rect, 3));
    }
    const y=(yMin+yMax)/2;
    if(y>top.y || y<bottom.y || xMax<=itemAt(top.edges, 0) || xMin>=itemAt(top.edges, columns))continue;
    const col=top.edges.findIndex((edge,i)=>i<columns && xMin>=edge-.5 && xMax<=itemAt(top.edges, i+1)+.5);
    if(col<0 || !str(block.text).trim() || level(block) || parts.some(p=>!key(p) || seen.has(key(p)))) return [];
    for (const p of parts)seen.add(key(p));
    if(y>=middle.y){
      if (titles.has(col) || yMin<middle.y-1 || yMax>top.y+1)return [];
      titles.set(col,block);
    }else itemAt(data, col).push({block,y});
  }
  const rows=Math.max(...data.map(c=>c.length));
  if (titles.size!==columns || rows<3 || (rows+1)*columns>3000 || data.filter(c=>c.length===rows).length<2 ||
      data.some(c=>c.length<rows*.7) || body/rows<header*.65 || body/rows>header*1.5)return [];
  const pitch=body/rows;
  const grid=Array.from({length:rows},()=>new Map<number,Fields>());
  for(const [col,entries] of data.entries()){
    for (const entry of entries){
      const index=Math.floor((middle.y-entry.y)/pitch);
      const row=grid[index];
      if(!row || row.has(col) || Math.abs(middle.y-(index+.5)*pitch-entry.y)>pitch*.425)return [];
      row.set(col,entry.block);
    }
  }
  if(grid.some(r=>r.size<Math.max(2,columns*.65)) || grid.filter(r=>r.size===columns).length<2)return [];
  const table='ruled-'+page;
  reports.push({page,rows:rows+1,columns,empty:grid.reduce((n,r)=>n+columns-r.size,0)});
  // With no vertical boundaries, blank cells cannot prove merges.
  return [titles,...grid].flatMap((line,row)=>Array.from({length:columns},(_,col)=>({
    ...(line.get(col)??{text:'',parts:[]}),table,rowIndex:row+1,columnIndex:col+1,
    rowSpan:1,columnSpan:1,role:row?'TD':'TH',
  })));
}

// Consecutive geometry fragments can occupy one baseline. Join only if
// their painted edges meet, or if a space is overprinted by the next run.
function flowLines(blocks:Fields[],owners:Map<string,string>){
  const lines:Fields[]=[];
  let current:{text:string;parts:Fields[]}|undefined,previous:Fields|undefined;
  for(const block of blocks){
    const parts=list(block.parts),first=parts[0],last=parts.at(-1);
    if (!first || !last || block.role!=='line' || block.evidence!=='geometry' || obj(block.region).kind!=='body' ||
        parts.some(p=>p.source!=='native'||!key(p)||owners.has(key(p)))){
      current=previous=undefined;lines.push(block);continue;
    }
    const rect=first.rect,end=previous?.rect;
    if (current && isBox(rect) && isBox(end) && Math.abs(end[1]-rect[1])<.35 &&
        Math.abs(end[3]-rect[3])<.5 && (Math.abs(end[2]-rect[0])<.5 ||
          /^\s+$/u.test(str(previous?.text)) && Math.abs(end[0]-rect[0])<.1)) {
      const offset=current.text.length;
      for (const part of parts)current.parts.push({...part,groupStart:offset+num(part.groupStart),groupEnd:offset+num(part.groupEnd)});
      current.text+=str(block.text);
    }else{
      current={...block,text:str(block.text),parts};
      lines.push(current);
    }
    previous=last;
  }
  return lines;
}

export async function convertPdfToDocx(source:DocumentEngine,id:string,target:DocumentEngine,blank:Uint8Array,
  filename:string,pages:number[],signal:AbortSignal,mode:unknown='flow') {
  if(mode!=='fixed'&&mode!=='flow')throw new RangeError('请选择流式或固定版面。');
  const full=obj(await source.project(id,{view:'pdf-output-input',pageLimit:0},signal));
  if(!pages.length||pages.length>80||pages.some(page=>!Number.isSafeInteger(page)||page<1||page>num(full.pageCount))) {
    throw new RangeError('请选择 1 至 80 个有效 PDF 页码。');
  }
  const layout=mode==='flow'?obj(await source.project(id,{view:'text',textFormat:'structured',pageNumbers:pages},signal)):{};
  const data=new Map(list(layout.pages).map(row=>[num(row.page),row]));
  const chosen=pages.map(page=>data.get(page)??{});
  const stories=runningStories(chosen);
  const report: {
    mode: typeof mode; paragraphs:number; styledRuns:number; tables:number; cells:number; pictures:number; headings:number;
    stories:typeof stories; inferred:number[]; inferredTables:InferredTable[]; rasterized:Region[]; omitted:Region[]; missingText:Region[];
    limitations:string[];
  }={mode,paragraphs:0,styledRuns:0,tables:0,cells:0,pictures:0,headings:0,
    stories,inferred:[],inferredTables:[],rasterized:[],omitted:[],missingText:[],
    limitations:['non-flow-layout','fonts-may-substitute','annotations-and-controls','interactive-actions']};
  const edit=randomUUID(),reopened=randomUUID();
  let count=0,length=0,totalBytes=0,blankAvailable=true;
  await target.open(open(edit,filename,blank));
  const word=async()=>obj(obj(await target.project(edit,{},signal)).word);
  const apply=(change:Fields)=>{signal.throwIfAborted();target.apply(edit,change)};
  try {
    apply({kind:'word.createStyle',styleId:'Normal',name:'Normal',styleType:'paragraph',
      paragraphFormat:{spaceAfter:6,lineSpacing:1.15,widowControl:true},runFormat:{fontSize:11}});
    for(const heading of new Set(chosen.flatMap(p=>list(p.paragraphs).map(level)).filter(Boolean))) {
      apply({kind:'word.createStyle',styleId:'Heading'+heading,name:'heading '+heading,styleType:'paragraph',quickFormat:true,basedOn:'Normal',next:'Normal',
        paragraphFormat:{outlineLevel:heading-1,spaceBefore:heading===1?12:8,spaceAfter:6,keepWithNext:true},
        runFormat:{bold:true,fontSize:Math.max(11,21-heading*2)}});
    }
    const existing=await word();
    const first=str(list(existing.blocks)[0]?.id);
    const sectionId=str(list(existing.sections)[0]?.id);
    if(!first||!sectionId)throw new Error('Missing native Word document paragraph or section');
    for(const {story,text,pageNumber} of stories)apply({kind:'word.setHeaderFooter',sectionId,story,type:'default',text,
      alignment:'center',...(pageNumber?{pageNumber}:{})});
    const put=(src:Source,cellId?:string)=>{
      const {block,page}=src;
      const text=clean(str(block.text));
      if(text!==block.text)report.missingText.push({page,id:block.id,kind:'characters',reason:'xml-control'});
      if(!text)return;
      if(++count>3000||(length+=text.length)>1_000_000)throw new RangeError('文字太多，请缩小转换的 PDF 页码范围。');
      const paragraphId=cellId??(blankAvailable?first:'word:para:'+(0x53000000+count).toString(16).toUpperCase());
      const heading=level(block);
      const styleId=heading?'Heading'+heading:'Normal';
      if(!cellId&&!blankAvailable)apply({kind:'word.insertParagraph',text,paragraphId,styleId});
      const runs=styledRuns(src);
      apply({kind:'word.setParagraph',paragraphId,runs,paragraphFormat:{styleId}});
      blankAvailable=false;
      report.styledRuns+=runs.length;
      if(!cellId)report.paragraphs++;
      if(heading)report.headings++;
    };
    const table=async(cells:Source[])=>{
      const rows=Math.max(...cells.map(({block:b})=>num(b.rowIndex)+num(b.rowSpan)-1));
      const columns=Math.max(...cells.map(({block:b})=>num(b.columnIndex)+num(b.columnSpan)-1));
      if(rows>1000||columns>63||rows*columns>3000){
        report.omitted.push({page:itemAt(cells, 0).page,kind:'table-grid',id:itemAt(cells, 0).block.table,reason:'word-grid-limit'});
        for(const c of cells)put(c);
        return;
      }
      apply({kind:'word.insertTable',rows,columns});
      blankAvailable=false;
      const grid=list((await word()).blocks).at(-1);
      if(grid?.type!=='table')throw new Error('无法创建 Word 表格。');
      const at=(row:number,column:number)=>list(list(grid.rows)[row-1]?.cells)[column-1];
      const merges:Fields[]=[];
      for(const cell of cells){
        const b=cell.block,r=num(b.rowIndex),c=num(b.columnIndex),h=num(b.rowSpan),w=num(b.columnSpan);
        const start=at(r,c),end=at(r+h-1,c+w-1);
        if (!start || !end) throw new Error('无法定位 Word 表格单元格。');
        put(cell,str(list(start.blocks)[0]?.id));
        if(h>1||w>1)merges.push({kind:'word.mergeTableCells',tableId:grid.id,startCellId:start.id,endCellId:end.id});
      }
      for(const change of merges.reverse())apply(change);
      report.tables++;
      report.cells+=cells.length;
    };
    const picture=async(page:number,pageData:Fields,image?:Fields,anchor?:string)=>{
      const asset=image?await source.asset(id,str(image.resourceId)):await source.render(id,page,signal);
      if(!asset||!['image/png','image/jpeg'].includes(asset.mimeType)){
        if(anchor)throw new Error('无法绘制 PDF 第 '+page+' 页，未生成缺页的 Word 副本。');
        report.omitted.push({page,kind:'image',id:image?.occurrenceId,reason:'unavailable-image-codec'});return;
      }
      if((totalBytes+=asset.bytes.byteLength)>48*1024*1024)throw new RangeError('图片总量超过 48 MiB，请缩小转换范围。');
      const w=num((image??pageData).width),h=num((image??pageData).height);
      const scale=anchor?1:Math.min(440/w,620/h,1);
      if(!(w>0&&h>0))throw new Error('无法确定 Word 图像尺寸。');
      const ext=asset.mimeType==='image/jpeg'?'jpg':'png';
      const name='PDF-'+page+'-'+(++report.pictures)+'.'+ext;
      apply({kind:'word.insertImage',fileName:name,alt:'PDF · '+page,width:w*scale,height:h*scale,
        ...(anchor?{paragraphId:anchor,offset:0,placement:'floating',horizontalOffset:0,verticalOffset:0}:{}),
        mimeType:asset.mimeType,base64:Buffer.from(asset.bytes).toString('base64')});
      blankAvailable=false;
    };
    let anchor=first;
    const sizes=list(full.pageSizes);
    for(const [index,page] of pages.entries()){
      signal.throwIfAborted();
      if(mode==='fixed'){
        // Each PDF page needs its own paper and page-relative origin, including mixed sizes.
        const paper=itemAt(sizes, page-1);
        let section=sectionId;
        if(index){
          const next='word:para:'+(0x54000000+index).toString(16).toUpperCase();
          apply({kind:'word.insertParagraph',text:'',paragraphId:next});
          apply({kind:'word.insertSectionBreak',afterParagraphId:anchor,sectionStart:'nextPage'});
          anchor=next;
          section=str(list((await word()).sections)[index]?.id);
          if(!section)throw new Error('无法为 PDF 第 '+page+' 页创建 Word 节。');
        }
        apply({kind:'word.setSectionLayout',sectionId:section,pageWidth:paper.width,pageHeight:paper.height,
          margins:{left:0,top:0,right:0,bottom:0}});
        await picture(page,paper,undefined,anchor);
        report.rasterized.push({page,kind:'whole-page',reason:'fixed-layout'});
        continue;
      }
      const content=data.get(page);
      if(!content){
        const skip=list(layout.skipped).find(p=>p.page===page);
        report.missingText.push({page,kind:'page',reason:str(skip?.reason)||'unreadable'});
        continue;
      }
      const pageData=list(obj(await source.project(id,{view:'pdf-output-input',page,pageOffset:page-1,pageLimit:1},signal)).pages)[0];
      if(!pageData) throw new Error('无法读取 PDF 第 ' + page + ' 页。');
      const blocks=list(content.paragraphs),images=list(pageData.images);
      if(!blocks.length&&images.length){
        await picture(page,pageData);
        report.rasterized.push({page,kind:'whole-page',reason:'no-text-layer'});
        report.missingText.push({page,kind:'page',reason:'image-without-text'});
        continue;
      }
      if(blocks.length&&obj(content.readingOrder).source!=='structure')report.inferred.push(page);
      const spans=new Map(list(content.spans).map(s=>[key(s),s]));
      const grids=new Map<string,Source[]>(),owners=new Map<string,string>();
      const cells=list(content.cells);
      const records=cells.length?cells:ruledTable(page,content,pageData,blocks,report.inferredTables);
      for(const block of records){
        const name=str(block.table);
        const rows=grids.get(name)??[];
        rows.push({page,block,spans});
        grids.set(name,rows);
        for(const part of list(block.parts))if(key(part))owners.set(key(part),name);
      }
      const emit=async(name:string)=>{
        const cells=grids.get(name);
        if(cells){await table(cells);grids.delete(name)}
      };
      const flow=obj(content.readingOrder).source==='geometry'?flowLines(blocks,owners):blocks;
      for(const block of flow){
        if(stories.some(s=>s.kind===obj(block.region).kind))continue;
        const parts=list(block.parts);
        const remaining=parts.filter(part=>!owners.has(key(part)));
        if(remaining.length===parts.length)put({page,block,spans});
        else {
          for(const part of parts){
            const owner=owners.get(key(part));
            if(owner)await emit(owner);
            else put({page,block:{...block,text:part.text,parts:[part]},spans});
          }
        }
      }
      for(const name of grids.keys())await emit(name);
      for(const image of images)await picture(page,pageData,image);
      if(images.length)report.limitations.push('images-after-page-text:'+page);
      const paints=list(pageData.renderOps).filter(item=>['fill','stroke','fillStroke','shadingFill'].includes(str(item.type)));
      if(paints.length)report.omitted.push({page,kind:'vector-paints',reason:'flow-layout',id:paints.length});
      for(const issue of list(pageData.annotations))report.omitted.push({page,kind:'annotation',reason:'not-body',id:issue.id});
      for(const warning of list(content.tableWarnings))report.omitted.push({page,kind:'table-grid',id:warning.id,reason:str(warning.code)});
      for(const issue of list(list(layout.unresolved).find(row=>row.page===page)?.issues)){
        if(issue.code==='no-direct-glyph-map'||issue.code==='no-source-anchor')continue;
        report.missingText.push({page,kind:'text',reason:str(issue.code),rect:issue.rect});
      }
    }
    if(!count&&!report.pictures&&!report.tables)throw new Error('所选 PDF 页面没有可转换的内容。');
    const bytes=await target.serialize(edit,false);
    await target.open(open(reopened,filename,bytes));
    try {
      const word=obj(obj(await target.project(reopened,{},signal)).word);
      const blocks=list(word.blocks);
      if(blocks.filter(b=>b.type==='table').length!==report.tables||
         blocks.filter(b=>b.type==='image').length!==report.pictures||
         blocks.filter(b=>b.type==='paragraph'&&b.text).length<report.paragraphs)
        throw new Error('重开 Word 文档时发现内容丢失。');
      if(mode==='fixed'){
        const sections=list(word.sections);
        const images=blocks.filter(b=>b.type==='image');
        for(const [i,page] of pages.entries()){
          const layout=obj(sections[i]?.pageLayout),paper=itemAt(sizes, page-1);
          for(const dimension of ['width','height']){
            const expected=num(paper[dimension]);
            if(Math.abs(num(layout[dimension])-expected)>.026||Math.abs(num(images[i]?.[dimension])-expected)>.001)
              throw new Error('Word 无法保留 PDF 第 '+page+' 页的原始纸张尺寸。');
          }
        }
      }
      const images:{key:string;asset:{bytes:Uint8Array;mimeType:string}}[]=[];
      for(const block of blocks)if(block.type==='image'){
        const key=str(block.resourceId);
        if(images.some(row=>row.key===key))continue;
        const asset=await target.asset(reopened,key);
        if(!asset)throw new Error('Word 副本中的图像不可读取。');
        images.push({key,asset});
      }
      return {filename,word,bytes,estimatedPages:report.inferred.length,report,images};
    }finally{target.close(reopened)}
  }finally{target.close(edit)}
}

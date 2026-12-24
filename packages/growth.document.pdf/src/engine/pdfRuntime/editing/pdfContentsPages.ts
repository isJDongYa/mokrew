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
import { itemAt } from '@mokrew/contracts/field-values';
import type { PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { decodePdfTextString, encodePdfTextStringHex } from '@mokrew/document/pdf/syntax/pdfTextString';
import { checkedPdfTimestamp } from '../syntax/pdfDate.js';
import { isPdfDict, isPdfRef } from '@mokrew/document/pdf/syntax/pdfValues';
import { buildPdfOutlineFonts, type Glyph } from './pdfOutlineFonts.js';
import { maxPdfObjectNumber, pdfDict, pdfRef } from '@mokrew/document/pdf/syntax/pdfObjectValues';
import { createPdfLinkAnnotationEntries } from './pdfLinkAnnotationEditing.js';
import { pdfAuthoredContentDraft } from './pdfAuthoredContentDraft.js';
import { extractPdfOutline } from '../document/pdfOutlineStructure.js';
import { extractPdfNamedDestinations } from '../document/pdfDestinationStructure.js';
import type { PdfDocumentModel } from '../document/pdfDocumentModel.js';

type Run={text:string;x:number;y:number;size:number;link?:true};
type Target={kind:'page';pageNumber:number}|{kind:'named';name:string};
type ContentsLink={x:number;y:number;width:number;height:number;target:Target};
type ContentsPage={kind:'pdf.writeContentsPage';title:string;topLevel:boolean;timestamp:string;pageNumber:number;runs:Run[];links:ContentsLink[];glyphs:Record<string,Glyph>};
type ContentsRow={title:string;pageNumber:number;depth:number;name?:string};
const width=612,height=792;
const pad=52, top=730,low=57;
const num=(value:number)=>String(Math.round(value*1000)/1000);
const cleaned=(value:unknown)=>typeof value!=='string'?'':value.replace(/[\s\p{Control}\p{Surrogate}\p{Bidi_Control}]+/gu,' ').trim();

export function pdfContentsRows(model:PdfDocumentModel,namePage:(page:number)=>string):ContentsRow[] {
  const out:ContentsRow[]=[];
  const visit=(items:ReturnType<typeof extractPdfOutline>,depth:number)=>{
    for(const item of items) {
      if(typeof item.pageNumber==='number' && cleaned(item.title)) out.push({
        title:cleaned(item.title),pageNumber:item.pageNumber,depth,
        ...(typeof item.destinationName==='string' && item.destinationName ? {name:item.destinationName} : {}),
      });
      visit(item.items,depth+1);
    }
  };
  const named=extractPdfNamedDestinations(model);
  visit(extractPdfOutline(model,named),0);
  if(out.length) return out;
  return model.getPages().map((_page:unknown,index:number)=>({title:namePage(index+1),pageNumber:index+1,depth:0}));
}

function requiredGlyph(glyphs:Record<string,Glyph>,char:string) {
  const glyph=glyphs[char];
  if (!glyph) throw new Error('目录字体缺少字形。');
  return glyph;
}

function measure(glyphs:Record<string,Glyph>,text:string,size:number) {
  return Array.from(text).reduce((sum,char)=>sum+requiredGlyph(glyphs,char).width*size/1000,0);
}

function lines(value:string,available:number,size:number,glyphs:Record<string,Glyph>) {
  const out:string[]=[];
  let current='',advance=0;
  for(const char of value) {
    const next=measure(glyphs,char,size);
    if(current && advance+next>available) {
      const lastSpace=current.lastIndexOf(' ');
      if(lastSpace>0) {
        out.push(current.slice(0,lastSpace));
        current=current.slice(lastSpace+1);
        advance=measure(glyphs,current,size);
      } else {
        out.push(current);
        current='';
        advance=0;
      }
    }
    if(current || char!==' ') { current+=char; advance+=next; }
  }
  if(current) out.push(current.trimEnd());
  return out;
}

export function pdfGeneratedContents(model:PdfDocumentModel) {
  const pages:number[]=[];
  let title='',topLevel=false;
  for(const [index,page] of model.getPages().entries()) {
    const piece=page.dict.entries.PieceInfo;
    if(!piece) continue;
    const info=model.resolve(piece);
    if(!isPdfDict(info)||!info.entries.MokrewContents) continue;
    const entry=model.resolve(info.entries.MokrewContents);
    if(!isPdfDict(entry)||!entry.entries.Private) continue;
    const data=model.resolve(entry.entries.Private);
    if(!isPdfDict(data)||data.entries.Version!==1 || typeof data.entries.Title!=='string') continue;
    pages.push(index+1);
    if(pages.length===1) {
      title=cleaned(decodePdfTextString(data.entries.Title));
      topLevel=data.entries.TopLevel===true;
    }
  }
  return {pages,title,topLevel};
}

export function planPdfContentsPages(model:PdfDocumentModel, request:Record<string,unknown>,
  localPageTitle:(page:number)=>string, glyphed:(texts:string[])=>Record<string,Glyph>) {
  const current=pdfGeneratedContents(model);
  const action=request.action??'add';
  if(!['add','update','remove'].includes(String(action)))throw new RangeError('请选择目录操作。');
  if(action==='add' && current.pages.length)throw new Error('已有生成的目录页，请更新或删除现有目录。');
  if(action!=='add'&&!current.pages.length)throw new Error('没有可更新或删除的目录页。');
  const removed=new Set(current.pages);
  const retained:number[]=[];
  const index=new Map<number,number>();
  for(let n=1;n<=model.getPages().length;n++) if(!removed.has(n))index.set(n,retained.push(n));
  if(!retained.length)throw new Error('至少需要保留一页正文。');
  const removal=removed.size?[{kind:'pdf.keepPages' as const,pageNumbers:retained}]:[];
  if(action==='remove')return {page:Math.min(itemAt(current.pages, 0),retained.length),count:0,rows:0,
    command:{kind:'document.batch' as const,commands:removal}};
  const title=cleaned(request.title??current.title);
  const topLevel=request.topLevel??current.topLevel;
  const position=request.position??current.pages[0];
  if(!title || title.length>100) throw new RangeError('目录标题必须是 1 至 100 个字符。');
  if(typeof topLevel!=='boolean') throw new TypeError('请选择有效的目录层级。');
  if(typeof position!=='number' || !Number.isSafeInteger(position) || position<1 || position>retained.length+1)
    throw new RangeError('请选择有效的目录插入位置。');
  const entries=pdfContentsRows(model,n=>localPageTitle(index.get(n)??n))
    .filter(row=>index.has(row.pageNumber)&&(!topLevel||row.depth===0))
    .flatMap(row=>{
      const pageNumber=index.get(row.pageNumber);
      return pageNumber===undefined ? [] : [{...row,pageNumber}];
    });
  const timestamp='D:'+new Date().toISOString().slice(0,19).replace(/[-:T]/gu,'')+'Z';
  if(!entries.length || entries.length>300 || entries.some(entry=>entry.title.length>1000))
    throw new RangeError('目录支持最多 300 个条目，每个标题最多 1000 字。');
  const glyphs=glyphed([title,...entries.map(entry=>entry.title),'0123456789. ']);
  const plans:{content:Run[];entries:{x:number;y:number;width:number;height:number;right:number;row:ContentsRow}[]}[]=[];
  let baseline=top;
  const addPage=()=>{
    const content:Run[]=[];
    let y=top;
    for(const text of lines(title,width-pad*2,24,glyphs)) {
      content.push({text,x:pad,y,size:24});
      y-=31;
    }
    const plan:typeof plans[number]={content,entries:[]};
    plans.push(plan);
    baseline=y-16;
    return plan;
  };
  let page=addPage();
  for(const row of entries) {
    const x=pad+Math.min(row.depth,8)*13;
    const size=12;
    const wrapped=lines(row.title,width-pad-x-55,size,glyphs);
    if(wrapped.length>29) throw new RangeError('单项目录标题超出一页。');
    if(baseline-wrapped.length*18<low) page=addPage();
    const y=baseline;
    for(const text of wrapped) {
      page.content.push({text,x,y:baseline,size,link:true});
      baseline-=18;
    }
    page.entries.push({x,y:baseline+13,width:width-pad-x,height:y-baseline+4,right:y,row});
    baseline-=5;
  }
  const created=plans.length;
  const insertions=plans.map((_,i)=>({kind:'pdf.insertBlankPage' as const,position:position+i,width,height}));
  const writes=plans.map<ContentsPage>((plan,i)=>{
    const links:ContentsLink[]=[];
    for(const {x,y,width:span,height:lineHeight,right,row} of plan.entries) {
      const pageNumber=row.pageNumber+(row.pageNumber>=position?created:0);
      const output=String(pageNumber);
      plan.content.push({text:output,x:width-pad-measure(glyphs,output,12),y:right,size:12,link:true});
      links.push({x,y,width:span,height:lineHeight,target:row.name?{kind:'named',name:row.name}:{kind:'page',pageNumber}});
    }
    const characters=new Set(plan.content.flatMap(run=>Array.from(run.text)));
    return {kind:'pdf.writeContentsPage',title,topLevel,timestamp,pageNumber:position+i,runs:plan.content,links,
      glyphs:Object.fromEntries([...characters].map(char=>[char,requiredGlyph(glyphs,char)]))};
  });
  return {page:position,count:created,rows:entries.length,command:{kind:'document.batch' as const,commands:[...removal,...insertions,...writes]}};
}

export function buildPdfContentsPage(model:PdfDocumentModel,command:ContentsPage) {
  const pages=model.getPages();
  const source=pages[command.pageNumber-1];
  if(!source||!isPdfRef(source.pageRef)||source.dict.entries.Contents!==undefined||source.dict.entries.Annots!==undefined)
    throw new Error('目录只能写入空白的原生 PDF 页。');
  if(!Array.isArray(command.runs)||!command.runs.length||command.runs.length>100
    ||!Array.isArray(command.links)||!command.links.length||command.links.length>40) throw new RangeError('目录页内容无法写入。');
  for(const {text,x,y,size} of command.runs) {
    if(!text||text!==cleaned(text)||text.length>1000||![x,y,size].every(Number.isFinite)
      ||x<0||y<0||x>width||y>height||size<=0||size>100) throw new RangeError('目录中文字的位置无效。');
  }
  const allowedNames=new Set(extractPdfNamedDestinations(model).map(entry=>entry.name));
  for(const {x,y,width:span,height:rowHeight,target} of command.links) {
    if(![x,y,span,rowHeight].every(Number.isFinite)||x<0||y<0||span<=0||rowHeight<=0||x+span>width||y+rowHeight>height
      || !target || target.kind==='page' && (!Number.isSafeInteger(target.pageNumber)||target.pageNumber<1||target.pageNumber>pages.length)
      || target.kind==='named' && !allowedNames.has(target.name)
      || !['page','named'].includes(target.kind)) throw new RangeError('目录链接的目标无效。');
  }
  let last=maxPdfObjectNumber(model);
  const objects:{ref:ReturnType<typeof pdfRef>;value:PdfValue}[]=[];
  const add=(value:PdfValue)=>{
    const ref=pdfRef(++last);
    objects.push({ref,value});
    return ref;
  };
  if(!command.title||command.title!==cleaned(command.title)||command.title.length>100||typeof command.topLevel!=='boolean')
    throw new RangeError('目录标题或层级无效。');
  checkedPdfTimestamp(command.timestamp);
  const pieceInfo=pdfDict({MokrewContents:pdfDict({LastModified:command.timestamp,Private:pdfDict({
    Version:1,Title:Buffer.from(encodePdfTextStringHex(command.title),'hex').toString('latin1'),TopLevel:command.topLevel,
  })})});
  const {codes,fonts}=buildPdfOutlineFonts(command,add,'MokrewContents');
  const content=command.runs.flatMap(({text,x,y,size,link})=>{
    const pieces:{font:string;hex:string}[]=[];
    for(const char of text) {
      const code=codes.get(char);
      if(!code)throw new Error('目录字体缺少字形。');
      const {font,hex}=code;
      const last=pieces.at(-1);
      if(last?.font===font) last.hex+=hex;
      else pieces.push({font,hex});
    }
    return ['q',link?'0.09 0.24 0.46 rg':'0.09 0.13 0.20 rg','BT','1 0 0 1 '+num(x)+' '+num(y)+' Tm',
      ...pieces.map(({font,hex})=>'/'+font+' '+num(size)+' Tf <'+hex+'> Tj'),'ET','Q'];
  }).join('\n');
  const links=command.links.map(link=>add(pdfDict(createPdfLinkAnnotationEntries(link,source.pageRef,pages))));
  objects.push({ref:source.pageRef,value:pdfDict({...source.dict.entries,
    PieceInfo:pieceInfo,LastModified:command.timestamp,
    Resources:pdfDict({...source.resources.entries,Font:pdfDict(fonts)}),Contents:add(pdfAuthoredContentDraft(content)),Annots:links})});
  return {objects};
}

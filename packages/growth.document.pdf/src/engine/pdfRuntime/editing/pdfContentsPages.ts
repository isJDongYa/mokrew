import { isPdfRef } from '@mokrew/document/pdf/syntax/pdfValues';
import { encodePdfTextStringHex } from '@mokrew/document/pdf/syntax/pdfTextString';
import { maxPdfObjectNumber, pdfDict, pdfName, pdfRef, pdfStream } from '@mokrew/document/pdf/syntax/pdfObjectValues';
import { createPdfLinkAnnotationEntries } from './pdfLinkAnnotationEditing.js';
import { pdfAuthoredContentDraft } from './pdfAuthoredContentDraft.js';
import { extractPdfOutline } from '../document/pdfOutlineStructure.js';
import { extractPdfNamedDestinations } from '../document/pdfDestinationStructure.js';
import type { PdfDocumentModel } from '../document/pdfDocumentModel.js';

type Segment=['m'|'l'|'c'|'h',...number[]];
type Glyph={width:number;path:Segment[]};
type Run={text:string;x:number;y:number;size:number;link?:true};
type Target={kind:'page';pageNumber:number}|{kind:'named';name:string};
type ContentsLink={x:number;y:number;width:number;height:number;target:Target};
type ContentsPage={kind:'pdf.writeContentsPage';pageNumber:number;runs:Run[];links:ContentsLink[];glyphs:Record<string,Glyph>};
type ContentsRow={title:string;pageNumber:number;depth:number;name?:string};
const width=612,height=792;
const pad=52, top=730,low=57;
const num=(value:number)=>String(Math.round(value*1000)/1000);
const ascii=(value:string)=>Buffer.from(value,'ascii');
const cleaned=(value:unknown)=>typeof value!=='string'?'':value.replace(/[\s\p{Control}\p{Surrogate}\p{Bidi_Control}]+/gu,' ').trim();
const operands={m:2,l:2,c:6,h:0} as const;

export function pdfContentsRows(model:PdfDocumentModel,namePage:(page:number)=>string):ContentsRow[] {
  const out:ContentsRow[]=[];
  const visit=(items:unknown,depth:number)=>{
    if(!Array.isArray(items)) return;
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

function measure(glyphs:Record<string,Glyph>,text:string,size:number) {
  return Array.from(text).reduce((sum,char)=>sum+glyphs[char]!.width*size/1000,0);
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

export function planPdfContentsPages(model:PdfDocumentModel, request:Record<string,unknown>,
  localPageTitle:(page:number)=>string, glyphed:(texts:string[])=>Record<string,Glyph>) {
  const title=cleaned(request.title);
  const position=request.position;
  const pageCount=model.getPages().length;
  if(!title || title.length>100) throw new RangeError('目录标题必须是 1 至 100 个字符。');
  if(typeof position!=='number' || !Number.isSafeInteger(position) || position<1 || position>pageCount+1)
    throw new RangeError('请选择有效的目录插入位置。');
  const entries=pdfContentsRows(model,localPageTitle);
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
    const plan={content,entries:[] as {x:number;y:number;width:number;height:number;right:number;row:ContentsRow}[]};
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
  const insertions=plans.map((_,i)=>({kind:'pdf.insertBlankPage',position:position+i,width,height}));
  const writes=plans.map((plan,i)=>{
    const links:ContentsLink[]=[];
    for(const {x,y,width:span,height:lineHeight,right,row} of plan.entries) {
      const pageNumber=row.pageNumber+(row.pageNumber>=position?created:0);
      const output=String(pageNumber);
      plan.content.push({text:output,x:width-pad-measure(glyphs,output,12),y:right,size:12,link:true});
      links.push({x,y,width:span,height:lineHeight,target:row.name?{kind:'named',name:row.name}:{kind:'page',pageNumber}});
    }
    const characters=new Set(plan.content.flatMap(run=>Array.from(run.text)));
    return {kind:'pdf.writeContentsPage',pageNumber:position+i,runs:plan.content,links,
      glyphs:Object.fromEntries([...characters].map(char=>[char,glyphs[char]!]))};
  });
  return {page:position,count:created,rows:entries.length,command:{kind:'document.batch',commands:[...insertions,...writes]}};
}

function prepareGlyphs(source:ContentsPage) {
  const output=new Map<string,Glyph&{bounds:number[]}>();
  let segments=0;
  for(const run of source.runs) for(const char of run.text) {
    if(output.has(char)) continue;
    const glyph=source.glyphs && Object.hasOwn(source.glyphs,char) ? source.glyphs[char] : undefined;
    if(output.size>=4096 || !glyph || !Number.isFinite(glyph.width) || glyph.width<0 || glyph.width>4000
      || !Array.isArray(glyph.path)||glyph.path.length>2048||(segments+=glyph.path.length)>120_000
      || glyph.path.some(segment=>!Array.isArray(segment)||!Object.hasOwn(operands,segment[0])
        ||segment.length!==operands[segment[0]]+1||segment.slice(1).some(value=>typeof value!=='number'||!Number.isFinite(value)||Math.abs(value)>5000))
      || !glyph.path.length && !/^\s$/u.test(char)) throw new RangeError('无效的目录文字字形');
    const points=glyph.path.flatMap(segment=>segment.slice(1) as number[]);
    const xs=points.filter((_,i)=>i%2===0),ys=points.filter((_,i)=>i%2===1);
    const bounds=points.length?[Math.min(...xs),Math.min(...ys),Math.max(...xs),Math.max(...ys)]:[0,0,0,0];
    output.set(char,{...glyph,bounds});
  }
  return output;
}

function cmap(chars:string[]) {
  const rows=chars.map((char,i)=>'<'+(i+1).toString(16).padStart(2,'0')+'> <'+encodePdfTextStringHex(char).slice(4)+'>');
  const maps=[];
  for(let from=0;from<rows.length;from+=64) {
    const group=rows.slice(from,from+64);
    maps.push(group.length+' beginbfchar\n'+group.join('\n')+'\nendbfchar');
  }
  return ascii(['/CIDInit /ProcSet findresource begin','12 dict begin','begincmap',
    '/CIDSystemInfo << /Registry (Adobe) /Ordering (UCS) /Supplement 0 >> def','/CMapName /MokrewContents def','/CMapType 2 def',
    '1 begincodespacerange','<00> <FF>','endcodespacerange',...maps,
    'endcmap','CMapName currentdict /CMap defineresource pop','end','end',''].join('\n'));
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
  const prepared=prepareGlyphs(command);
  let last=maxPdfObjectNumber(model);
  const objects:{ref:ReturnType<typeof pdfRef>;value:unknown}[]=[];
  const add=(value:unknown)=>{
    const ref=pdfRef(++last);
    objects.push({ref,value});
    return ref;
  };
  const codes=new Map<string,{font:string;hex:string}>();
  const fonts:Record<string,ReturnType<typeof pdfRef>>={};
  const characters=[...prepared.keys()];
  for(let offset=0;offset<characters.length;offset+=255) {
    const font='MokrewContents'+(offset/255+1);
    const chars=characters.slice(offset,offset+255);
    const names=chars.map((char,i)=>{
      const code=i+1;
      codes.set(char,{font,hex:code.toString(16).padStart(2,'0')});
      return 'g'+code;
    });
    const box=[0,0,0,0];
    const widths:number[]=[];
    const refs=chars.map(char=>{
      const {width,path,bounds}=prepared.get(char)!;
      widths.push(width);
      for(const i of [0,1,2,3]) box[i]=i<2?Math.min(box[i]!,bounds[i]!):Math.max(box[i]!,bounds[i]!);
      const outline=path.map(([name,...args])=>[...args.map(num),name].join(' '));
      const header=[width,0,...bounds].map(num).join(' ')+' d1';
      return add(pdfAuthoredContentDraft([header,...outline,...(path.length?['f']:[])].join('\n')));
    });
    fonts[font]=add(pdfDict({Type:pdfName('Font'),Subtype:pdfName('Type3'),Name:pdfName(font),FontBBox:box,
      FontMatrix:[.001,0,0,.001,0,0],CharProcs:pdfDict(Object.fromEntries(names.map((value,i)=>[value,refs[i]]))),
      Encoding:pdfDict({Type:pdfName('Encoding'),Differences:[1,...names.map(pdfName)]}),
      FirstChar:1,LastChar:chars.length,Widths:widths,Resources:pdfDict({}),ToUnicode:add(pdfStream(cmap(chars)))}));
  }
  const content=command.runs.flatMap(({text,x,y,size,link})=>{
    const pieces:{font:string;hex:string}[]=[];
    for(const char of text) {
      const {font,hex}=codes.get(char)!;
      if(pieces.at(-1)?.font===font) pieces.at(-1)!.hex+=hex;
      else pieces.push({font,hex});
    }
    return ['q',link?'0.09 0.24 0.46 rg':'0.09 0.13 0.20 rg','BT','1 0 0 1 '+num(x)+' '+num(y)+' Tm',
      ...pieces.map(({font,hex})=>'/'+font+' '+num(size)+' Tf <'+hex+'> Tj'),'ET','Q'];
  }).join('\n');
  const links=command.links.map(link=>add(pdfDict(createPdfLinkAnnotationEntries(link,source.pageRef,pages))));
  objects.push({ref:source.pageRef,value:pdfDict({...source.dict.entries,
    Resources:pdfDict({...source.resources.entries,Font:pdfDict(fonts)}),Contents:add(pdfAuthoredContentDraft(content)),Annots:links})});
  return {objects};
}

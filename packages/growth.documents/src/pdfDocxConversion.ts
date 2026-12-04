import {randomUUID} from 'node:crypto';
import type {DocumentEngine,OpenDocument} from '@mokrew/contracts/document-engine';

type Fields=Record<string,unknown>;
type Item=Fields&{text:string;x:number;y:number;width:number;height:number;readingLine?:number;structureElementId?:string;writingMode?:number};
type Paragraph={text:string;heading:number;group:string};
const obj=(value:unknown):Fields=>value && typeof value==='object' && !Array.isArray(value)?value as Fields:{};
const list=(value:unknown):Fields[]=>Array.isArray(value)?value.map(obj):[];
const str=(value:unknown):string=>typeof value==='string'?value:'';
const num=(value:unknown):number=>typeof value==='number'?value:0;
const open=(id:string,name:string,bytes:Uint8Array):OpenDocument=>({id,name,bytes,history:[],cursor:0,cleanCursor:0});
const blocks=new Set(['Title','P','H','H1','H2','H3','H4','H5','H6','Caption','LBody','BlockQuote','Code','TH','TD','Note','Footnote']);

function textJoin(left:string,right:string,newLine:boolean,wideSpace:boolean) {
  if(!left || !right || /\s$/u.test(left) || /^\s/u.test(right)) return left+right;
  if(newLine && left.endsWith('\u00ad')) return left.slice(0,-1)+right;
  if((newLine||wideSpace) && !/[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}]$/u.test(left)) return left+' '+right;
  return left+right;
}

function flowItems(page:Fields,tags:Map<string,Fields>):Paragraph[] {
  const items=list(page.textItems).filter(item=>str(item.text)) as Item[];
  const paragraphs:Paragraph[]=[];
  let previous:Item|undefined, group='', firstX=0;
  for(const item of items) {
    let node=tags.get(item.structureElementId??'');
    let role='';
    while(node) {
      role=str(obj(node.effectiveRole).role)||str(node.type);
      if(blocks.has(role)) break;
      node=tags.get(str(node.treeParentId));
    }
    const key=str(node?.id);
    const heading=role==='Title'||role==='H'?1:/^H[1-6]$/u.test(role)?Number(role[1]):0;
    const newLine=previous!==undefined &&
      (Math.abs(item.y-previous.y)>Math.max(2,Math.min(previous.height,item.height)*.55)
        || item.writingMode===1 && item.readingLine!==previous.readingLine);
    const separated=key!==group || !key && previous!==undefined && newLine &&
      (Math.abs(previous.y-item.y)>Math.max(previous.height,item.height)*1.9
        || Math.abs(item.x-firstX)>Math.max(previous.height,item.height)*1.5
        || Math.abs(previous.height-item.height)>Math.max(previous.height,item.height)*.3);
    if(!paragraphs.length || separated) {
      paragraphs.push({text:item.text,heading,group:key});
      firstX=item.x;
    } else {
      const paragraph=paragraphs.at(-1)!;
      const wideSpace=previous!==undefined && item.x-(previous.x+previous.width)>Math.max(1,previous.height*.18);
      paragraph.text=textJoin(paragraph.text,item.text,newLine,wideSpace);
    }
    previous=item;
    group=key;
  }
  return paragraphs.map(paragraph=>({...paragraph,text:paragraph.text.trim()})).filter(({text})=>text);
}

export async function convertPdfToDocx(source:DocumentEngine,id:string,target:DocumentEngine,blank:Uint8Array,
  filename:string,pages:number[],signal:AbortSignal) {
  const full=obj(await source.project(id,{view:'workbench',pageLimit:0},signal));
  if(!pages.length||pages.length>80||pages.some(page=>!Number.isSafeInteger(page)||page<1||page>num(full.pageCount))) {
    throw new RangeError('请选择 1 至 80 个有效 PDF 页码。');
  }
  const tags=new Map(list(obj(full.logicalStructure).elements).map(tag=>[str(tag.id),tag]));
  const paragraphs:Paragraph[]=[];
  let estimatedPages=0, length=0, previousPage=0;
  for(const page of pages) {
    signal.throwIfAborted();
    const data=list(obj(await source.project(id,{view:'workbench',page,pageOffset:page-1,pageLimit:1},signal)).pages)[0];
    if(!data) continue;
    const flow=flowItems(data,tags);
    if(flow.length && obj(data.readingOrder).source!=='structure') estimatedPages++;
    for(const [index,paragraph] of flow.entries()) {
      // OOXML stores Unicode characters, omitting NUL and other XML-invalid control codes.
      const text=paragraph.text.replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/gu,'');
      const previous=paragraphs.at(-1);
      if(!text) continue;
      if(index===0 && page===previousPage+1 && previous && paragraph.group && paragraph.group===previous.group) {
        previous.text=textJoin(previous.text,text,true,false);
      } else paragraphs.push({...paragraph,text});
      length+=text.length;
    }
    previousPage=page;
    if(paragraphs.length>3_000 || length>1_000_000) throw new RangeError('文字太多，请缩小转换的 PDF 页码范围。');
  }
  if(!paragraphs.length) throw new Error('所选 PDF 页面没有可转换的文字。');
  const edit=randomUUID(),reopened=randomUUID();
  await target.open(open(edit,filename,blank));
  try {
    target.apply(edit,{kind:'word.createStyle',styleId:'Normal',name:'Normal',styleType:'paragraph',
      paragraphFormat:{spaceAfter:6,lineSpacing:1.15,widowControl:true},runFormat:{fontSize:11}});
    for(const heading of new Set(paragraphs.map(paragraph=>paragraph.heading).filter(Boolean))) {
      target.apply(edit,{kind:'word.createStyle',styleId:'Heading'+heading,name:'heading '+heading,styleType:'paragraph',quickFormat:true,basedOn:'Normal',next:'Normal',
        paragraphFormat:{outlineLevel:heading-1,spaceBefore:heading===1?12:8,spaceAfter:6,keepWithNext:true},
        runFormat:{bold:true,fontSize:Math.max(11,21-heading*2)}});
    }
    const existing=obj(obj(await target.project(edit,{},signal)).word);
    const first=str(list(existing.blocks)[0]?.id);
    if(!first) throw new Error('Missing native Word document paragraph');
    const format=(heading:number)=>({styleId:heading?'Heading'+heading:'Normal'});
    const initial=paragraphs[0]!;
    target.apply(edit,{kind:'word.setParagraph',paragraphId:first,runs:[{text:initial.text}],paragraphFormat:format(initial.heading)});
    for(const paragraph of paragraphs.slice(1)) {
      signal.throwIfAborted();
      target.apply(edit,{kind:'word.insertParagraph',text:paragraph.text,...format(paragraph.heading)});
    }
    const bytes=await target.serialize(edit,false);
    await target.open(open(reopened,filename,bytes));
    try {
      const word=obj(obj(await target.project(reopened,{},signal)).word);
      if(list(word.blocks).length!==paragraphs.length) throw new Error('Native PDF to DOCX conversion lost paragraph content');
      return {filename,word,bytes,estimatedPages};
    } finally { target.close(reopened); }
  } finally { target.close(edit); }
}

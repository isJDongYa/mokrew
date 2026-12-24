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
import { itemAt, isList } from '@mokrew/contracts/field-values';
import { pdfPageAt, pdfBoxCoordinates } from '@mokrew/document/pdf/document/pdfPageTree';
import { type PdfRefValue, type PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type {CanvasEnvironment} from '@mokrew/contracts/environment';
import {record} from '@mokrew/contracts/schema';
import {createBlankPdfAst} from './blank-pdf.js';
import {createScanPdfAst} from './scan-compose.js';
import {applyPdfDocumentAstMutation,compilePdfDocumentAst,parsePdfDocumentAst} from './engine/pdfRuntime/document/pdfDocumentAst.js';
import {pdfAuthoredContentDraft,stagePdfAuthoredContentDrafts} from './engine/pdfRuntime/editing/pdfAuthoredContentDraft.js';
import {buildPdfOutlineFonts} from './engine/pdfRuntime/editing/pdfOutlineFonts.js';
import {pdfDict,pdfName,pdfRef} from '@mokrew/document/pdf/syntax/pdfObjectValues';
import {pdfSystemGlyphs} from './engine/pdfRuntime/font/pdfSystemGlyphs.js';

type Environment=Parameters<typeof pdfSystemGlyphs>[1];

function textPages(data:Buffer,environment:Environment,signal:AbortSignal) {
  let text:string;
  try { text=new TextDecoder('utf-8',{fatal:true}).decode(data) }
  catch { throw new Error('请选择 UTF-8 编码的文本文件。') }
  if(!text.trim() || /[\x00-\x08\x0b\x0c\x0e-\x1f]/u.test(text))throw new Error('请输入有效的 UTF-8 正文。');
  const lines=text.replace(/\r\n?/gu,'\n').replaceAll('\t','    ').split('\n');
  let glyphs: ReturnType<typeof pdfSystemGlyphs>;
  try { glyphs=pdfSystemGlyphs(lines,environment) }
  catch(error){
    throw new Error('无法生成可搜索正文，请检查本机可用字体。'+(error instanceof Error?error.message:''));
  }
  const size=12,leading=19,margin=52;
  const blank=createBlankPdfAst();
  const [,,width,height]=pdfBoxCoordinates(pdfPageAt(blank.pages,1).mediaBox);
  const pageLines=Math.floor((height-2*margin)/leading);
  const rows:string[]=[];
  for(const line of lines){
    signal.throwIfAborted();
    let run='',advance=0;
    for(const c of line){
      const glyph=glyphs[c];
      if(!glyph) throw new Error('无法生成可搜索正文，请检查本机可用字体。');
      const dx=glyph.width*size/1000;
      if(advance+dx>width-2*margin){rows.push(run);run='';advance=0}
      run+=c;advance+=dx;
    }
    rows.push(run);
    if(rows.length>pageLines*200)throw new RangeError('文本导入一次最多 200 页。');
  }
  const objects:{ref:ReturnType<typeof pdfRef>;value:PdfValue}[]=[];
  let last=3;
  const add=(value:PdfValue)=>{
    const ref=pdfRef(++last);
    objects.push({ref,value});
    return ref;
  };
  const {codes,fonts}=buildPdfOutlineFonts({runs:rows.map(text=>({text})),glyphs},add,'MokrewText');
  const kids: PdfRefValue[]=[];
  for(let i=0;i<rows.length;i+=pageLines){
    const ops:string[]=[];
    for(const [line,row] of rows.slice(i,i+pageLines).entries()){
      if(!row)continue;
      ops.push('BT','1 0 0 1 '+margin+' '+(height-margin-size-line*leading).toFixed(4)+' Tm');
      let font='',hex='';
      for(const c of row){
        const code=codes.get(c);
      if(!code) throw new Error('无法生成可搜索正文，请检查本机可用字体。');
        if(font!==code.font) {
          if(hex)ops.push('<'+hex+'> Tj');
          font=code.font;hex='';
          ops.push('/'+font+' '+size+' Tf');
        }
        hex+=code.hex;
      }
      ops.push('<'+hex+'> Tj','ET');
    }
    const contents=add(pdfAuthoredContentDraft(ops.join('\n')));
    const page=pdfDict({Type:pdfName('Page'),Parent:pdfRef(2),MediaBox:[0,0,width,height],
      Resources:pdfDict({Font:pdfDict(fonts)}),Contents:contents});
    if(i)kids.push(add(page));
    else {objects.push({ref:pdfRef(3),value:page});kids.push(pdfRef(3))}
  }
  objects.push({ref:pdfRef(2),value:pdfDict({Type:pdfName('Pages'),Count:kids.length,Kids:kids})});
  return applyPdfDocumentAstMutation(blank,stagePdfAuthoredContentDrafts(blank.model,{objects}));
}

export async function projectPdfPageSource(input:unknown,drawing:CanvasEnvironment,environment:Environment,signal:AbortSignal) {
  const source=record(input,'页面来源');
  const name=source.name;
  if(typeof name!=='string'||!name||name.length>256||/[\/\\]/u.test(name))throw new Error('页面来源名称无效。');
  const files=source.files;
  if(!isList(files)||!files.length||files.length>64)throw new RangeError('一次选择 1 至 64 张图片或页面。');
  let size=0;
  const content=files.map(f=>{
    const file=record(f,'来源页');
    if(typeof file.base64!=='string'||(size+=file.base64.length)>80*1024*1024)throw new RangeError('来源页内容过大。');
    const {width,height}=file;
    if(source.kind==='office'){
      if(typeof width!=='number'||!Number.isFinite(width)||width<1||width>14400||
         typeof height!=='number'||!Number.isFinite(height)||height<1||height>14400)
        throw new Error('打印投影的页面尺寸无效。');
      return {name,bytes:Buffer.from(file.base64,'base64'),paper:{width,height}};
    }
    return {name,bytes:Buffer.from(file.base64,'base64')};
  });
  signal.throwIfAborted();
  const txt=source.kind==='text';
  if(txt ? !/\.txt$/iu.test(name)||content.length!==1||size>1_400_000 : source.kind!=='image'&&source.kind!=='office')
    throw new Error('请选择 UTF-8 文本、受支持的图片或 Office 打印页。');
  const ast=txt?textPages(itemAt(content, 0).bytes,environment,signal):
    await createScanPdfAst(drawing,content,name,{paper:'image',orientation:'auto',margin:0,dpi:96},signal);
  signal.throwIfAborted();
  const bytes=compilePdfDocumentAst(ast,{mode:'full'});
  const checked=parsePdfDocumentAst(bytes);
  if(checked.pages.length!==ast.pages.length||checked.model.objectReferences.unresolved.length) {
    throw new Error('页面来源引用不完整。');
  }
  return {name,pages:checked.pages.length,dataBase64:bytes.toString('base64')};
}

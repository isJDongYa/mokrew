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
import { isMatrix } from '@mokrew/contracts/pdf-values';
import { isObject, itemAt } from '@mokrew/contracts/field-values';
import type { PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfEnvironment } from '../pdfTypes.js';
import { privateValue } from '../privateEntries.js';
import { pdfShapeMap } from '../content/pdfShapedSpan.js';
import { decodePdfTextString, encodePdfTextStringHex } from '@mokrew/document/pdf/syntax/pdfTextString';
import { interpretPdfPage } from '../content/pdfPageInterpreter.js';
import { readPdfDocumentContentStreamAst, replacePdfContentStreamAstNodes } from '../document/pdfDocumentAst.js';
import { createParsedPdfDocumentFromModel } from '../document/pdfParsedDocument.js';
import type { parsePdfDocumentModel } from '../document/pdfDocumentModel.js';
import { createPdfFontDefinition } from '../font/pdfFontDefinition.js';
import { decodeAndMeasurePdfText } from '../font/pdfTextRun.js';
import { invertPdfMatrix, multiplyPdfMatrix } from '../geometry/pdfGeometry.js';
import { pdfDictFromValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfName, isPdfRef, objectKey } from '@mokrew/document/pdf/syntax/pdfValues';
import { assertPageOwnedContentStream, encodePdfTextForFont, pageContentSources, validatePdfReplaceTextCommand } from './pdfPageTextEditing.js';
import { maxPdfObjectNumber, pdfDict, pdfName, pdfRef } from '@mokrew/document/pdf/syntax/pdfObjectValues';
import { planPdfSubsetFallback } from './pdfSubsetFallback.js';
import { planPdfEditableFont } from './pdfEditableFont.js';
import { measurePdfTextBlock } from './pdfTextBlockLayout.js';
import type { PdfTextBlockOptions } from './pdfTextBlockLayout.js';

const typographyKey = 'MokrewTypography';
type Pdf = ReturnType<typeof parsePdfDocumentModel>;
type Ref = ReturnType<typeof pdfRef>;
type Font = ReturnType<typeof createPdfFontDefinition>;
type OperationDraft = Parameters<typeof replacePdfContentStreamAstNodes>[1][number];
type NativeRun = {
  ctm: number[];
  textMatrix: number[];
  textLineMatrix: number[];
  textState: { fontName:string; fontSize:number; charSpacing:number; wordSpacing:number; horizontalScale:number; textRise:number; renderingMode:number; leading:number };
  font: Font;
  decoded: { text:string; vertical?:boolean; advance:number; glyphs:{ text:string; codeBytes:number[]; advance:number }[] };
};
type Style = { family?:string; size?:number; color?:number[]; opacity?:number; bold?:boolean; italic?:boolean;
  underline?:boolean; strike?:boolean; rise?:'super'|'sub'|'normal'; spacing?:number; risePoints?:number; fitOriginal?:boolean };
type StyleCommand = { kind:string; pageNumber:number; target:{ streamObjectNumber:number;streamGenerationNumber:number;operatorIndex:number;textOperandIndex:number };
  start:number; end:number; style?:Style; replacement?:{text:string; fontBase64:string; fitOriginal?:boolean;missingOnly?:boolean;extendLine?:boolean}; layout?:PdfTextBlockOptions };

const allowedTextSetup = new Set(['Tf','Tc','Tw','Tz','TL','Tr','Ts','Td','TD','T*','Tm']);
const trailingTextPositions = new Set(['Td','T*','Tm']);
const allowedStyles = new Set(['family','size','color','opacity','bold','italic','underline','strike','rise','spacing','risePoints','fitOriginal']);
const wrapperPrefix=new Set(['rg','RG','gs']);
const wrapperSuffix=new Set(['cm','w','m','l','S']);
const families = ['Helvetica','Times','Courier'];
const node = (operator:string, operands:import('@mokrew/document/pdf/syntax/pdfValues').PdfValue[]=[])=>({operator,operands});
const distinctName=(entries:Record<string,unknown>,hint:string)=>{
  let name=hint;
  for(let suffix=1;Object.hasOwn(entries,name);suffix++) name=hint+suffix;
  return name;
};

// Only rewrite a complete, independently positioned group produced by the
// shaped text writer. No unrelated text, marked content or paths may occur
// between the anchor and the closing ET.
function shapedGroup(nodes:readonly OperationDraft[],start:number,operation:number) {
  const marker=nodes[operation-2];
  if(marker?.operator!=='BDC'||marker.operandError||marker.operands.length!==2||
    !isPdfName(marker.operands[0]) || (marker.operands[0]).value!=='Span' ||
    nodes.slice(start+1,operation-2).map(n=>n.operator).join(' ')!=='Tf Tc Tw Tz Ts Tr TL Tm')return;
  const properties=pdfDictFromValue(marker.operands[1])?.entries;
  const text=decodePdfTextString(properties?.ActualText);
  if(!properties||!text||properties.MokrewShape!==1||!Array.isArray(properties.Ranges))return;
  if(Object.keys(properties).some(key=>!['MokrewShape','ActualText','Ranges','Advance','First'].includes(key)))return;
  const count=properties.Ranges.length/2;
  if(!Number.isSafeInteger(count))return;
  const shape=pdfShapeMap(text,properties,count);
  const close=operation-1+2*count;
  if(!shape || nodes[close]?.operator!=='EMC'||nodes[close+1]?.operator!=='ET')return;
  if(nodes.slice(start,close+2).some(n=>n.operandError))return;
  const matrix=nodes[operation-3]?.operands;
  if(!isMatrix(matrix))return;
  for(let i=0;i<count;i++){
    const pos=nodes[operation+2*i-1],show=nodes[operation+2*i];
    if(!pos || !show || pos.operator!=='Tm'||pos.operands.length!==6||!pos.operands.every(Number.isFinite)||
      show.operator!=='Tj'||show.operands.length!==1||typeof show.operands[0]!=='string'||
      show.operands[0].length!==2||Buffer.from(show.operands[0],'latin1').readUInt16BE()!==i+1)return;
  }
  return {...shape,text,matrix:[...matrix],end:close+1};
}

// Changes of size and tracking preserve every unselected glyph origin. Compare
// painted runs in the selected text's local basis, including rotated baselines.
function checkInlineClearance(run:NativeRun,others:NativeRun[],before:number,after:number,suffix:string,
  font:Font,codes:string,size:number,spacing:number,fitOriginal:boolean) {
  const {textState:state}=run;
  const direction=Math.sign(state.horizontalScale);
  const measured=decodeAndMeasurePdfText(codes,font,{...state,fontSize:size,charSpacing:spacing});
  let edge=0,advance=0;
  for (const glyph of measured.glyphs) {
    if (spacing<state.charSpacing && glyph.width*direction>0 && glyph.advance*direction<=0)
      throw new RangeError('字符间距过密，字形将停止前进或反向排列。请增大字符间距。');
    if (glyph.text.trim()) edge=Math.max(edge,advance+direction*glyph.width);
    advance+=direction*glyph.advance;
  }
  const original=direction*(after-before);
  if (edge<=original+.01) return;
  const inverse=invertPdfMatrix(multiplyPdfMatrix(run.ctm,run.textMatrix));
  if (!inverse) throw new Error('无法核对当前文字行的方向。');
  let limit=Infinity;
  const check=(glyphs:NativeRun['decoded']['glyphs'],offset:number,scale:number)=>{
    for (const glyph of glyphs) {
      if (glyph.text.trim()) {
        const start=(offset-before)*direction;
        if (start>=original-.01) limit=Math.min(limit,start);
        break;
      }
      offset+=scale*glyph.advance;
    }
  };
  if (suffix) check(decodeAndMeasurePdfText(suffix,run.font,state).glyphs,after,1);
  for (const next of others) {
    if (next===run) continue;
    const [a,b,,d,x,y]=multiplyPdfMatrix(inverse,multiplyPdfMatrix(next.ctm,next.textMatrix));
    if (Math.abs(b)>.001*Math.abs(a) || Math.abs(y+d*next.textState.textRise-state.textRise)>.1*state.fontSize) continue;
    check(next.decoded.glyphs,x,a);
  }
  if (edge<=limit+.01) return;
  // A format painter copies the type size. If that would cover the next
  // untouched glyph, fit only the selected ink using the PDF text scale (Tz).
  // Direct size and spacing changes must still report the conflicting widths.
  if (fitOriginal && original>0) return state.horizontalScale*original/edge;
  throw Object.assign(new RangeError('字号或字距会覆盖相邻文字。可用 '+Number(limit.toFixed(2))+
    '，需要 '+Number(edge.toFixed(2))+' 个文字单位。请减小字号或字距。'),{code:'PDF_TEXT_COLLISION'});
}

export function planPdfTextStyle(model:Pdf, command:StyleCommand, environmentBonds: PdfEnvironment | undefined, inspect?:'layout'|'style'|'replacement') {
  validatePdfReplaceTextCommand({...command,text:''});
  const replacing=command.kind==='pdf.replaceTextWithFont';
  const reflowing=command.kind==='pdf.reflowTextBlock';
  const restoring=command.kind==='pdf.clearTextStyle';
  const style=command.style ?? {};
  if (replacing ? !command.replacement || typeof command.replacement.text!=='string' || Object.keys(style).length>0
    : reflowing ? !command.layout || Object.keys(style).length>0
    : restoring || inspect==='style' ? Object.keys(style).length>0
    : !Object.keys(style).length || Object.keys(style).some(key=>!allowedStyles.has(key))) {
    throw new Error('请选择要修改的文字格式。');
  }
  if (style.family!==undefined && !families.includes(style.family) || style.size!==undefined && (!Number.isFinite(style.size)||style.size<1||style.size>300)
    || style.spacing!==undefined && (!Number.isFinite(style.spacing)||Math.abs(style.spacing)>50)
    || style.opacity!==undefined && (!Number.isFinite(style.opacity)||style.opacity<0||style.opacity>1)
    || style.color!==undefined && (!Array.isArray(style.color)||style.color.length!==3||style.color.some(v=>!Number.isFinite(v)||v<0||v>1))
    || style.rise!==undefined && !['super','sub','normal'].includes(style.rise)
    || style.risePoints!==undefined && (!Number.isFinite(style.risePoints)||Math.abs(style.risePoints)>300)) throw new RangeError('PDF 文字格式参数无效。');
  if (style.fitOriginal!==undefined && (typeof style.fitOriginal!=='boolean' || style.size===undefined))
    throw new TypeError('适配原字宽需要指定要刷入的字号。');
  for (const flag of [style.bold,style.italic,style.underline,style.strike]) {
    if (flag!==undefined && typeof flag!=='boolean') throw new TypeError('PDF 文字式样必须是布尔值。');
  }
  const page=model.getPages()[command.pageNumber-1];
  if (!page) throw new RangeError('请选择现有 PDF 页面。');
  const key=objectKey(command.target.streamObjectNumber,command.target.streamGenerationNumber);
  const source=pageContentSources(model,page).find(({key:refKey}:{key:string})=>key===refKey);
  if (!source || source.stream.dict.entries.F!==undefined) throw new Error('源文字流无法安全编辑。');
  assertPageOwnedContentStream(model,page,source);
  const ast=readPdfDocumentContentStreamAst(model,source.stream,{ref:source.ref});
  const operation=command.target.operatorIndex;
  const start=ast.nodes.slice(0,operation).findLastIndex(({operator})=>operator==='BT');
  const showing=ast.nodes[operation];
  const shown=showing?.operands.at(-1);
  const single=showing?.operator==='TJ' ? Array.isArray(shown) && shown.filter(item=>typeof item==='string').length===1
    : showing?.operator==='Tj' || showing?.operator==="'" || showing?.operator==='"';
  const group=start>=0 && replacing && !command.replacement?.missingOnly ? shapedGroup(ast.nodes,start,operation) : undefined;
  let end=group?.end ?? operation+1;
  while (end<ast.nodes.length && trailingTextPositions.has(itemAt(ast.nodes, end).operator) && !itemAt(ast.nodes, end).operandError) end++;
  const independent=!!group || ast.nodes[end]?.operator==='ET' && ast.nodes.slice(start+1,operation).every(({operator})=>allowedTextSetup.has(operator));
  const groupEnd=independent ? end : ast.nodes.findIndex(({operator:indexed},index)=>index>operation && (indexed==='BT' || indexed==='ET'));
  const canSplit=command.kind==='pdf.setTextStyle' && showing?.operator==='Tj' && ast.nodes[groupEnd]?.operator==='ET'
    && !ast.nodes.slice(start+1,operation).some(({operator})=>operator==='ET');
  if (start<0 || command.target.textOperandIndex!==0 || !single || showing?.operandError || !independent && !canSplit) {
    throw new Error('这个选区跨越了共享文字格式块。请选择一个可独立设置格式的文字对象。');
  }

  const document=createParsedPdfDocumentFromModel(model);
  let run:NativeRun|undefined;
  const neighbours:NativeRun[]=[];
  const checkSpacing=style.size!==undefined || style.spacing!==undefined;
  let pathOpen=false;
  let hasTextClip=false;
  let measuredAdvance=0;
  let appearance:{color:number[];opacity:number}|undefined;
  interpretPdfPage('text-style.pdf',document,page,undefined,environmentBonds,undefined,undefined,{
    operator(_value:unknown,ref:Ref|undefined,index:number,_resources:unknown,graphics:{fillColor:number[];fillAlpha:number},path: {pathOpen:boolean}) {
      if (ref && objectKey(ref.objectNumber,ref.generationNumber)===key && index===operation) {
        pathOpen=path.pathOpen;
        appearance={color:[...graphics.fillColor],opacity:graphics.fillAlpha};
      }
    },
    text(candidate:NativeRun & {stream?:Ref;operatorIndex:number;textOperandIndex:number}) {
      if (checkSpacing && !candidate.decoded.vertical && ![3,7].includes(candidate.textState.renderingMode)) neighbours.push(candidate);
      const ref=candidate.stream;
      if (!ref || objectKey(ref.objectNumber,ref.generationNumber)!==key) return;
      if (candidate.operatorIndex>start && candidate.operatorIndex<groupEnd && candidate.textState.renderingMode>=4) hasTextClip=true;
      if(group && candidate.operatorIndex>=operation && candidate.operatorIndex<group.end)measuredAdvance+=candidate.decoded.advance;
      if (candidate.operatorIndex===operation && candidate.textOperandIndex===0) run=candidate;
    },
  });
  if (!run || run.decoded.vertical || run.textState.renderingMode!==0 || !independent && hasTextClip
    || pathOpen && (style.underline || style.strike)) {
    throw new Error('这个文字对象的绘制状态无法安全改写。');
  }
  if(run.font.shaped || group) {
    if(!group || !run.font.shaped || run.font.program?.issue || command.start!==0 || command.end!==group.text.length ||
      Math.abs(measuredAdvance-group.advance)>.01 || run.textState.charSpacing!==0 || run.textState.horizontalScale<=0)
      throw new Error('请选中整段塑形文字并使用替换字体，不能拆分改写字形。');
    run={...run,textMatrix:group.matrix,decoded:{text:group.text,vertical:false,advance:measuredAdvance,
      glyphs:[{text:group.text,codeBytes:[0],advance:measuredAdvance}]}};
  }
  const {decoded,textMatrix,textState}=run;
  if (!Number.isSafeInteger(command.start) || !Number.isSafeInteger(command.end) || command.start<0 || command.end>decoded.text.length || command.end<=command.start) {
    throw new RangeError('请选择有效的 PDF 字符范围。');
  }
  let markerIndex=start-1, markerEnd=end+1;
  while(markerIndex>=0 && wrapperPrefix.has(itemAt(ast.nodes,markerIndex).operator)) markerIndex--;
  while(markerEnd<ast.nodes.length && wrapperSuffix.has(itemAt(ast.nodes,markerEnd).operator)) markerEnd++;
  const marker=ast.nodes[markerIndex];
  const tags=marker?.operator==='BDC' ? pdfDictFromValue(marker.operands[1])?.entries : undefined;
  const baseline=privateValue(tags, typographyKey);
  function isTypography(value: PdfValue | undefined):value is [import('@mokrew/document/pdf/syntax/pdfValues').PdfNameValue,number,number,number,number,number,number] {
    return Array.isArray(value) && value.length===7 && isPdfName(value[0]) &&
      value.slice(1).every(n=>typeof n==='number' && Number.isFinite(n));
  }
  const authored=isTypography(baseline) &&
    ast.nodes[markerIndex-1]?.operator==='q' && ast.nodes[markerEnd]?.operator==='Q' && ast.nodes[markerEnd+1]?.operator==='EMC';
  if (inspect==='style') {
    const displayName=String(run.font.displayName ?? '');
    const family=families.find(name=>displayName.startsWith(name));
    const captured:Style={size:textState.fontSize,spacing:textState.charSpacing,risePoints:textState.textRise,
      ...appearance,
      ...(family ? {family,bold:/Bold/u.test(displayName),italic:/Italic|Oblique/u.test(displayName)} : {}),
      ...(authored ? {underline:tags?.Underline===true,strike:tags?.Strike===true} : {}),
    };
    return {objects:[],captured};
  }
  const parts:{codes:number[];advance:number}[]=[{codes:[],advance:0},{codes:[],advance:0},{codes:[],advance:0}];
  let offset=0;
  for (const glyph of decoded.glyphs) {
    const next=offset+glyph.text.length;
    if (offset<command.start && next>command.start || offset<command.end && next>command.end) throw new Error('不能拆分一个原生字形。');
    const part=itemAt(parts, offset<command.start ? 0 : offset<command.end ? 1 : 2);
    part.codes.push(...glyph.codeBytes);
    part.advance+=glyph.advance;
    offset=next;
  }
  const bytes=(index:number)=>Buffer.from(itemAt(parts, index).codes).toString('latin1');
  if (!itemAt(parts, 1).codes.length) throw new Error('所选文字没有可修改的原生字形。');
  const set=(fontName:string,fontSize:number,charSpacing:number,textRise:number,scale=textState.horizontalScale)=>[
    node('Tf',[pdfName(fontName),fontSize]),node('Tc',[charSpacing]),node('Tw',[textState.wordSpacing]),
    node('Tz',[scale]),node('Ts',[textRise]),node('Tr',[0]),node('TL',[textState.leading]),
  ];
  const oldSet=set(textState.fontName,textState.fontSize,textState.charSpacing,textState.textRise);
  const block=(offset:number,codes:string,properties=oldSet)=>[
    node('BT'),...properties,node('Tm',multiplyPdfMatrix(textMatrix,[1,0,0,1,offset,0])),node('Tj',[codes]),node('ET'),
  ];
  const before=itemAt(parts, 0).advance;
  const after=before+itemAt(parts, 1).advance;
  function decoration(x:number,width:number,size:number,rise:number,underline:boolean,strike:boolean) {
    if (!underline && !strike) return [];
    const line=(y:number)=>[node('m',[x,y]),node('l',[x+width,y]),node('S')];
    return [node('cm',textMatrix),node('w',[Math.max(.35,size*.055)]),
      ...(underline ? line(rise-size*.12) : []),...(strike ? line(rise+size*.28) : [])];
  }
  if (restoring) {
    if (!authored) throw new Error('请选择已单独应用格式的原生文字。');
    const [originalFont,size,charSpacing,wordSpacing,horizontalScale,rise,leading]=baseline;
    const fonts=pdfDictFromValue(model.resolve(page.resources.entries.Font));
    const dictionary=pdfDictFromValue(model.resolve(fonts?.entries[originalFont.value]));
    if (!dictionary) throw new Error('找不到文字块应用直接式样前的字体。');
    const font=createPdfFontDefinition(model.objects,originalFont.value,dictionary,null,environmentBonds);
    const originalText=encodePdfTextForFont(decoded.text.slice(command.start,command.end),font);
    const restored=[node('BT'),node('Tf',[originalFont,size]),node('Tc',[charSpacing]),node('Tw',[wordSpacing]),
      node('Tz',[horizontalScale]),node('Ts',[rise]),node('Tr',[0]),node('TL',[leading]),
      node('Tm',multiplyPdfMatrix(textMatrix,[1,0,0,1,before,0])),
      {...ast.nodes[operation],operator:'Tj',operands:[originalText]},node('ET')];
    // Each surviving run owns its marker and decorations. Keep the original
    // glyph advances as anchors even when the restored font has other metrics.
    const underline=tags?.Underline===true,strike=tags?.Strike===true;
    const keep=(part:0|2,x:number)=>{
      const {codes,advance}=itemAt(parts, part);
      if (!codes.length) return [];
      const lines=Number(underline)+Number(strike);
      const suffix=ast.nodes.slice(end+1,markerEnd).map(n=>n.operator).join(' ');
      if (pathOpen && lines || suffix!==(lines ? 'cm w'+' m l S'.repeat(lines) : '') ||
        ast.nodes.slice(start,end+1).map(n=>n.operator).join(' ')!=='BT Tf Tc Tw Tz Ts Tr TL Tm Tj ET' ||
        !tags || Object.keys(tags).some(k=>![typographyKey,'Underline','Strike'].includes(k))) {
        throw new Error('当前文字包含其他绘制内容，不能拆分清除格式。');
      }
      const prefix=ast.nodes.slice(markerIndex-1,start).map(n=>node(n.operator,[...n.operands]));
      return [...prefix,...block(x,bytes(part)),
        ...decoration(x,advance,textState.fontSize,textState.textRise,underline,strike),node('Q'),node('EMC')];
    };
    const nodes:OperationDraft[]=[...ast.nodes];
    nodes.splice(markerIndex-1,markerEnd+3-markerIndex,...keep(0,0),...restored,...keep(2,after));
    return {objects:[],contentStreams:[{ref:source.ref,ast:replacePdfContentStreamAstNodes(ast,nodes)}]};
  }
  let reflow:ReturnType<typeof measurePdfTextBlock> | undefined;
  if (reflowing && command.layout) {
    if (command.start!==0 || command.end!==decoded.text.length) throw new Error('请选取完整的原生文字块。');
    if(run.font.program?.issue)throw new Error('当前段落的内嵌字库不可用，不能重排。');
    reflow=measurePdfTextBlock(run.font,textState,command.layout,{model,target:key+':'+operation});
    if (inspect==='layout') {
      const {lines,usedWidth,usedHeight,overflow}=reflow;
      return {objects:[],layout:{lines:lines.map(({text,x,y,width,start,end,final,paragraph})=>({text,x,y,width,start,end,final,paragraph})),work:reflow.work,paragraphs:reflow.params,usedWidth,usedHeight,overflow,unfitted:reflow.unfitted,fontSize:textState.fontSize}};
    }
    if (reflow.overflow) {
      const first=itemAt(reflow.unfitted, 0);
      throw new Error('新文字超出了选定文字块。首个未容纳行范围 ['+first.start+', '+first.end+')。请扩大范围或缩短文字。');
    }
  }
  const resources={...page.resources.entries};
  const objects:{ref:Ref;value:PdfValue}[]=[];
  let nextObject=maxPdfObjectNumber(model)+1;
  let font=run.font, name=textState.fontName, selected=bytes(1);
  let shaped:ReturnType<typeof planPdfEditableFont>['shaped'];
  let fallback:ReturnType<typeof planPdfSubsetFallback>|undefined;
  if (replacing && command.replacement) {
    const {missingOnly,extendLine,fontBase64,text}=command.replacement;
    if ([missingOnly,extendLine,command.replacement.fitOriginal].some(v=>v!==undefined && typeof v!=='boolean'))
      throw new Error('替代字体选项无效。');
    if (extendLine && (!missingOnly || command.end!==decoded.text.length))
      throw new Error('仅能在原文字对象末端按缺字范围延长。请保留后方的原生文字。');
    const fonts={...pdfDictFromValue(model.resolve(resources.Font))?.entries};
    if (missingOnly) fallback=planPdfSubsetFallback(model,pdfDictFromValue(model.resolve(fonts[textState.fontName])),run,
      command.start,command.end,text,fontBase64,()=>pdfRef(nextObject++));
    const embedded=fallback?.embedded ?? planPdfEditableFont(fontBase64,text,()=>pdfRef(nextObject++),model,undefined,!missingOnly);
    shaped=embedded.shaped;
    if(shaped && (!(textState.horizontalScale>0)||!(textState.fontSize>0)||textState.charSpacing!==0))
      throw new Error('此文字的水平比例、字号或额外字距不支持连写。');
    const matching=Object.keys(fonts).find(key=>isPdfRef(fonts[key]) &&
      fonts[key].objectNumber===embedded.fontRef.objectNumber && fonts[key].generationNumber===embedded.fontRef.generationNumber);
    name=matching ?? distinctName(fonts,'MokrewEmbedded');
    const {fontSize,charSpacing,horizontalScale}=textState;
    const width=fallback?.width ?? (embedded.advance*fontSize/1000+embedded.encoded.length/2*charSpacing)*horizontalScale/100;
    const available=itemAt(parts, 1).advance;
    const fits=width<=available+.01 || extendLine===true;
    if (inspect==='replacement') {
      // A glyph supplied by the replacement font says nothing about the ability
      // to recover the same text through the original PDF character map.
      let originalCanEncode=false;
      if (!group) {
        try {
          const encoded=encodePdfTextForFont(text,run.font);
          originalCanEncode=decodeAndMeasurePdfText(encoded,run.font,textState).text===text;
        } catch (error) {
          const code=isObject(error)?error.code:undefined;
          if (code!=='PDF_FONT_UNENCODABLE' && code!=='PDF_FONT_MISSING_GLYPH') throw error;
        }
      }
      return {objects:[],replacement:{width,available,fits,fontSize,originalCanEncode,replacementCanRender:true,
        ...(fallback?{family:embedded.family,ranges:fallback.pieces.map(({codes,...piece})=>piece)}:{})}};
    }
    if ((missingOnly || command.replacement.fitOriginal) && !fits) throw new RangeError('替代字形超出了所选原生文字的宽度。请缩短替换文字或扩大选区。');
    selected=embedded.encoded;
    objects.push(...embedded.objects);
    if (!matching) resources.Font=pdfDict({...fonts,[name]:embedded.fontRef});
  } else if (style.family!==undefined || style.bold!==undefined || style.italic!==undefined) {
    const before=String(font.displayName ?? '');
    const family=style.family ?? families.find(item=>before.startsWith(item));
    if (!family) throw new Error('请选择一个可以匹配粗体或斜体的字体。');
    const bold=style.bold ?? /Bold/u.test(before);
    const italic=style.italic ?? /Italic|Oblique/u.test(before);
    const base=family==='Times' ? 'Times-'+(bold ? italic?'BoldItalic':'Bold' : italic?'Italic':'Roman')
      : family+(bold || italic ? '-'+(bold?'Bold':'')+(italic?'Oblique':'') : '');
    const fonts={...pdfDictFromValue(model.resolve(resources.Font))?.entries};
    name=distinctName(fonts,'MokrewTextStyle');
    const ref=pdfRef(nextObject++);
    const value=pdfDict({Type:pdfName('Font'),Subtype:pdfName('Type1'),BaseFont:pdfName(base),Encoding:pdfName('WinAnsiEncoding')});
    font=createPdfFontDefinition(model.objects,name,value,null,environmentBonds);
    selected=encodePdfTextForFont(decoded.text.slice(command.start,command.end),font);
    objects.push({ref,value});
    resources.Font=pdfDict({...fonts,[name]:ref});
  }
  const size=style.size ?? textState.fontSize;
  const rise=style.risePoints ?? (style.rise==='super' ? size*.36 : style.rise==='sub' ? -size*.24 : style.rise==='normal' ? 0 : textState.textRise);
  const spacing=style.spacing ?? textState.charSpacing;
  const scale=checkSpacing
    ? checkInlineClearance(run,neighbours,before,after,bytes(2),font,selected,size,spacing,style.fitOriginal===true) ?? textState.horizontalScale
    : textState.horizontalScale;
  const recordStyle=!reflowing && !replacing;
  const reuseWrapper=recordStyle && authored && command.start===0 && command.end===decoded.text.length;
  const underline=style.underline ?? (reuseWrapper && tags?.Underline===true);
  const strike=style.strike ?? (reuseWrapper && tags?.Strike===true);
  if (pathOpen && (underline || strike)) throw new Error('当前打开的绘图路径无法安全添加文字装饰。');
  const graphics=[node('q')];
  if (recordStyle) {
    const original=authored ? baseline : [pdfName(textState.fontName),textState.fontSize,textState.charSpacing,textState.wordSpacing,
      textState.horizontalScale,textState.textRise,textState.leading];
    graphics.push(node('BDC',[pdfName('Span'),pdfDict({[typographyKey]:original,Underline:underline,Strike:strike})]));
  }
  const color=style.color ?? (reuseWrapper ? appearance?.color : undefined);
  if (color) graphics.push(node('rg',color),node('RG',color));
  const opacity=style.opacity ?? (reuseWrapper ? appearance?.opacity : undefined);
  if (opacity!==undefined) {
    const states={...pdfDictFromValue(model.resolve(resources.ExtGState))?.entries};
    const state=distinctName(states,'MokrewTextAlpha');
    resources.ExtGState=pdfDict({...states,[state]:pdfDict({Type:pdfName('ExtGState'),ca:opacity,CA:opacity})});
    graphics.push(node('gs',[pdfName(state)]));
  }
  const geometry=()=>{
    if(!reflow||!command.layout)return [];
    const gaps:string[]=[];
    let cursor=0;
    const text=command.layout.text.replace(/\r\n?/gu,'\n').replace(/\t/gu,'    ');
    for(const line of reflow.lines) if(line.codes) {
      gaps.push(text.slice(cursor,line.start));
      cursor=line.end;
    }
    gaps.push(text.slice(cursor));
    const {width,height,lineHeight}=command.layout;
    const settings=reflow.params.map(p=>[p.indent,p.hanging,p.before,p.after,p.lineHeight,p.align]);
    return [node('DP',[pdfName('MokrewTextGeometry'),pdfDict({Width:width,Height:height,LineHeight:lineHeight,Gaps:gaps,Paragraphs:settings})])];
  };
  const reflowNodes=reflow?.lines.flatMap(({x,y,codes,justified})=>[
    node('Tm',multiplyPdfMatrix(textMatrix,[1,0,0,1,x,y])),
    ...(codes ? [justified ? node('TJ',[justified]) : node('Tj',[codes])] : []),
  ]);
  const positioned=()=>{
    if(!shaped || !command.replacement)return;
    const scale=size/1000,h=scale*textState.horizontalScale/100;
    const actual=command.replacement.text;
    const properties={MokrewShape:1, ActualText:Buffer.from(encodePdfTextStringHex(actual),'hex').toString('latin1'),
      First:[itemAt(shaped.glyphs, 0).x*h,itemAt(shaped.glyphs, 0).y*scale],Advance:shaped.advance*h,
      Ranges:shaped.glyphs.flatMap(g=>[g.start,g.end])};
    if(!pdfShapeMap(actual,properties,shaped.glyphs.length))throw new Error('塑形结果不能安全对应到原文字簇。');
    const origin=multiplyPdfMatrix(textMatrix,[1,0,0,1,before,0]);
    const operators=shaped.glyphs.flatMap(({x,y},i)=>[
      node('Tm',multiplyPdfMatrix(origin,[1,0,0,1,x*h,y*scale])),
      node('Tj',[selected.slice(2*i,2*i+2)]),
    ]);
    return [node('BT'),...set(name,size,0,rise),node('Tm',origin),
      node('BDC',[pdfName('Span'),pdfDict(properties)]),...operators,node('EMC'),node('ET')];
  };
  const selectedBlock=positioned() ?? (fallback ? fallback.pieces.flatMap(piece=>
    block(before+piece.offset,piece.codes,piece.fallback?set(name,size,spacing,rise):oldSet)) : reflowNodes ? [node('BT'),...oldSet,
      ...(command.layout?.spacing!==undefined ? [node('Tc',[command.layout.spacing])] : []),
      ...geometry(),...reflowNodes,...(command.layout?.spacing!==undefined ? [node('Tc',[textState.charSpacing])] : []),node('ET')] : block(before,selected,set(name,size,spacing,rise,scale)));
  const selectedShowing=selectedBlock.find(value=>value.operator==='TJ' || value.operator==='Tj');
  if (selectedShowing) Object.assign(selectedShowing,{meta:itemAt(ast.nodes,operation).meta});
  const replacement=[...(itemAt(parts, 0).codes.length ? block(0,bytes(0)) : []),...graphics,...selectedBlock];
  if (underline || strike) {
    const width=decodeAndMeasurePdfText(selected,font,{...textState,fontSize:size,charSpacing:spacing,horizontalScale:scale}).advance;
    replacement.push(...decoration(before,width,size,rise,underline,strike));
  }
  replacement.push(node('Q'),...(recordStyle ? [node('EMC')] : []));
  if (!reuseWrapper) replacement.push(...(itemAt(parts, 2).codes.length ? block(after,bytes(2)) : [node('BT'),...oldSet,node('ET')]));
  const firstNode=!independent ? operation : reuseWrapper ? markerIndex-1 : start;
  const lastNode=!independent ? operation+1 : reuseWrapper ? markerEnd+2 : end+1;
  if (!independent) {
    if(!isMatrix(run.textLineMatrix))throw new Error('无法恢复文字行的坐标。');
    const [a,b,,,x,y]=run.textLineMatrix;
    const magnitude=a*a+b*b;
    const advanceUnit=textState.fontSize*textState.horizontalScale/100;
    if (!(magnitude>0) || !advanceUnit) throw new Error('无法恢复原生文字行的后续位置。');
    const priorAdvance=((itemAt(textMatrix, 4)-x)*a+(itemAt(textMatrix, 5)-y)*b)/magnitude;
    // A positioning-only TJ advances the text matrix without changing the line matrix used by Td and T*.
    replacement.unshift(node('ET'));
    replacement.push(node('BT'),...oldSet,node('Tm',run.textLineMatrix),
      node('TJ',[[-1000*(priorAdvance+decoded.advance)/advanceUnit]]));
  }
  const nodes:OperationDraft[]=[...ast.nodes];
  nodes.splice(firstNode,lastNode-firstNode,...replacement);
  if (resources.Font!==page.resources.entries.Font || resources.ExtGState!==page.resources.entries.ExtGState) {
    objects.push({ref:page.pageRef,value:pdfDict({...page.dict.entries,Resources:pdfDict(resources)})});
  }
  return {objects,contentStreams:[{ref:source.ref,ast:replacePdfContentStreamAstNodes(ast,nodes)}]};
}

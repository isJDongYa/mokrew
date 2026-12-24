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
type Location={components?:number;operator:string;operatorIndex:number;nodeId?:string;stream?:number[];intent:string};
type Fallback={reason:string;alternate?:string;intent?:string;rejectedAlternate?:string;ref?:{objectNumber:number;generationNumber:number}};
export type ColorFallbackEvent={alternate?:string;derivedFromOperands?:boolean;message?:string;colorOperators:Location[];affected:Location[];truncated?:boolean};
type State={strokeColorIssue?:ColorFallbackEvent;fillColorIssue?:ColorFallbackEvent};
const stroke=new Set(['S','s','B','b','B*','b*']);
const fill=new Set(['f','f*','F','B','b','B*','b*']);
const glyph=new Set(['Tj','TJ',"'",'"']);

// Diagnostics live for one page interpretation only. The immutable ICC bytes
// and cached transform never retain a document, graphics state or location.
export function pdfColorFallbacks(diagnostics:unknown[],pageNumber:number,state:State,location:()=>Location) {
  const issues=new Map<string,ColorFallbackEvent>();
  function append(event:ColorFallbackEvent|undefined,field:'affected'|'colorOperators',at:Location) {
    if(!event)return;
    const lines=event[field],last=lines.at(-1);
    if(last && last.operatorIndex===at.operatorIndex && String(last.stream)===String(at.stream))return;
    if(lines.length>=128)event.truncated=true;
    else lines.push(at);
  }
  function note({reason,alternate,ref,intent,rejectedAlternate}:Fallback) {
    if(diagnostics.length>=1000)return;
    const at=location();
    if (intent && (at.operator==='Do' || at.operator==='BI')) at.intent=intent;
    const id=[ref?.objectNumber,ref?.generationNumber,reason,alternate].join(':');
    let event=issues.get(id);
    if(!event) {
      event={affected:[],colorOperators:[]};
      issues.set(id,event);
      diagnostics.push(Object.assign(event,{pageNumber,source:'pdf-color',code:'pdf-color.icc-fallback',
        severity:'warning',target:'sRGB',reason,alternate,...(rejectedAlternate?{rejectedAlternate}:{}),objectNumber:ref?.objectNumber,generationNumber:ref?.generationNumber,
        message:alternate?'ICC 转换不可用，使用 '+alternate:'缺少有效 ICC 配置，无法确定原色彩空间'}));
    }
    if(!alternate && at.components && ['sc','scn','SC','SCN'].includes(at.operator)) {
      event.alternate=at.components>=4?'DeviceCMYK':at.components>=3?'DeviceRGB':'DeviceGray';
      event.derivedFromOperands=true;
      event.message='ICC 不可用，按绘制指令中的分量使用 '+event.alternate;
    }
    append(event,'colorOperators',at);
    if(['CS','SC','SCN'].includes(at.operator))state.strokeColorIssue=event;
    else if(['cs','sc','scn'].includes(at.operator))state.fillColorIssue=event;
    else append(event,'affected',at);
  }
  function before(op:string,textMode:number) {
    if(op==='cs'||op==='g'||op==='rg'||op==='k'||op==='sc'||op==='scn')state.fillColorIssue=undefined;
    if(op==='CS'||op==='G'||op==='RG'||op==='K'||op==='SC'||op==='SCN')state.strokeColorIssue=undefined;
    const mode=glyph.has(op)?(textMode??0)%4:-1;
    if(state.fillColorIssue && (fill.has(op)||mode===0||mode===2))append(state.fillColorIssue,'affected',location());
    if(state.strokeColorIssue && (stroke.has(op)||mode===1||mode===2))append(state.strokeColorIssue,'affected',location());
  }
  return {note,before};
}

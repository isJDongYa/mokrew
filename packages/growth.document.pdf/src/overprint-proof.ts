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
import {processColorants} from './engine/pdfRuntime/graphics/pdfProcessScreenProof.js';

type Space={kind:string;colorantName?:string;colorantNames?:string[];alternate?:Space | null;tintTransform?:unknown};
type ColorContext={evaluateFunction(fn:unknown,inputs:number[]):number[]|null|undefined};
type Brush={kind:string;names:string[];tints:number[]};
type Command={type:string;ink?:Brush;[key:string]:unknown};
type Alternate={names:string[];convert:(values:number[])=>number[];fn:unknown};
type State={fill:Brush;stroke:Brush;op:boolean;OP:boolean;mode:number;fillAlpha:number;strokeAlpha:number};
const clamp=(value:number)=>Math.max(0,Math.min(1,value));
const processInks:string[]=[...processColorants];
const black:Brush={kind:'DeviceGray',names:['Black'],tints:[1]};

function unsupported(reason:string):never {
  throw new Error('当前页无法模拟叠印（'+reason+'）。可关闭叠印查看普通印刷预览。');
}
function cmyk(kind:string,components:number[]){
  if(!isList(components)||!components.every(Number.isFinite))unsupported('无效色值');
  const values=components.map(clamp);
  if(kind==='DeviceCMYK' && values.length===4)return values;
  if(kind==='DeviceGray' && values.length===1)return [0,0,0,1-itemAt(values, 0)];
  if(kind==='DeviceRGB' && values.length===3){
    const [r=0,g=0,b=0]=values,white=Math.max(r,g,b);
    return white?[1-r/white,1-g/white,1-b/white,1-white]:[0,0,0,1];
  }
  return unsupported('不支持的分色空间 '+kind);
}

// Collect original colorants during interpretation, before RGB conversion
// discards the distinction between a zero process component and an absent ink.
export function pdfOverprintProof(){
  const groups:Alternate[]=[];
  const names=[...processInks];
  const seen=new Map<string,Alternate>();
  function brush(space:Space,components:number[],context:ColorContext):Brush{
    const kind=space.kind;
    if(kind==='Separation'||kind==='DeviceN'){
      const inks=kind==='Separation'?[space.colorantName??'']:space.colorantNames??[];
      if(!inks.length||!inks.every(Boolean)||inks.length!==components.length||!components.every(Number.isFinite)
        ||new Set(inks).size!==inks.length||inks.length>12)unsupported('色版定义不完整');
      if(inks.includes('All')&&inks.length!==1)unsupported('多通道套版色');
      const spots=inks.filter(n=>n!=='All' && n!=='None' && !processInks.includes(n));
      if(spots.length){
        const existing=seen.get(itemAt(spots, 0));
        if(!existing){
          const alternate=space.alternate;
          if(!alternate||spots.some(n=>seen.has(n))||names.length+spots.length>12)
            unsupported('专色相互冲突或超过 8 个');
          const group:Alternate={names:inks,fn:space.tintTransform,convert:values=>{
            const alt=context.evaluateFunction(space.tintTransform,values);
            if(!alt)unsupported('专色转换函数');
            return cmyk(alternate.kind,alt);
          }};
          group.convert(components);
          groups.push(group);
          for(const spot of spots){names.push(spot);seen.set(spot,group)}
        } else if(existing.names.length!==inks.length || existing.names.some((n,i)=>n!==inks[i]) ||
          existing.fn!==space.tintTransform)unsupported('同名专色定义不一致');
      }
      return {kind,names:inks,tints:components.map(clamp)};
    }
    const tints=cmyk(kind,components);
    return kind==='DeviceGray'?{kind,names:['Black'],tints:[itemAt(tints, 3)]}:{kind,names:processInks,tints};
  }
  function compose(planes:Uint8Array[],output:Uint8ClampedArray,transform:(values:number[],intent:string)=>number[]|null,signal:AbortSignal){
    const lookup=new Map<string,number[]>();
    const mapping=groups.map(group=>group.names.map(n=>processInks.includes(n)?-1:names.indexOf(n)));
    const inks=new Array<number>(planes.length);
    for(let i=0;i<itemAt(planes, 0).length;i++){
      if((i&4095)===0)signal.throwIfAborted();
      let key='';
      for(let c=0;c<planes.length;c++){
        const value=itemAt(itemAt(planes, c), i);
        key+=String.fromCharCode(value);
        inks[c]=value/255;
      }
      let rgb=lookup.get(key);
      if(!rgb){
        const values=inks.slice(0,4);
        // Spot plates remain independent until final soft proof. Only spot
        // inputs enter the alternate transform. Process values already have
        // their own plates and must not be applied a second time.
        for(const [j,group] of groups.entries()){
          const tints=itemAt(mapping, j).map(index=>index<0?0:itemAt(inks, index));
          if(!tints.some(Boolean))continue;
          const extra=group.convert(tints);
          for(let k=0;k<4;k++)values[k]=1-(1-itemAt(values, k))*(1-itemAt(extra, k));
        }
        rgb=transform(values,'RelativeColorimetric')??unsupported('输出 ICC 无法转换');
        if(lookup.size>=65536)unsupported('颜色组合过多');
        lookup.set(key,rgb);
      }
      for(let c=0;c<3;c++)output[i*4+c]=Math.round(clamp(itemAt(rgb, c))*255);
      output[i*4+3]=255;
    }
  }
  return {brush,names,compose};
}

// undefined means preserve this plate. Zero means knock it out.
function inkCoverage(brush:Brush,ink:string,overprint:boolean,mode:number){
  if(brush.names.every(n=>n==='None'))return;
  if(brush.names[0]==='All')return brush.tints[0];
  const i=brush.names.indexOf(ink);
  if(i<0)return overprint?undefined:0;
  const tint=itemAt(brush.tints, i);
  if(overprint && mode===1 && brush.kind==='DeviceCMYK' && tint===0)return;
  return tint;
}

export function plateCommands(source:readonly Command[],ink:string){
  const stack:State[]=[];
  const ops:Command[]=[];
  let state:State={fill:black,stroke:black,op:false,OP:false,mode:0,fillAlpha:1,strokeAlpha:1};
  function colors(){
    const fill=inkCoverage(state.fill,ink,state.op,state.mode);
    const stroke=inkCoverage(state.stroke,ink,state.OP,state.mode);
    ops.push({type:'setGraphicsAlpha',fillAlpha:fill===undefined?0:state.fillAlpha,strokeAlpha:stroke===undefined?0:state.strokeAlpha});
    if(fill!==undefined)ops.push({type:'setFillColor',color:Array<number>(3).fill(1-fill)});
    if(stroke!==undefined)ops.push({type:'setStrokeColor',color:Array<number>(3).fill(1-stroke)});
  }
  colors();
  for(const op of source){
    switch(op.type){
      case 'save':stack.push({...state});break;
      case 'restore':state=stack.pop()??unsupported('图形状态栈不匹配');break;
      case 'setFillColor':
      case 'setStrokeColor':
        if(!op.ink)unsupported('缺少原生油墨信息');
        state[op.type==='setFillColor'?'fill':'stroke']=op.ink;
        colors();
        continue;
      case 'setOverprint':
        state.op=op.fill===true;state.OP=op.stroke===true;state.mode=Number(op.mode);
        colors();
        continue;
      case 'setGraphicsAlpha':
        state.fillAlpha=Number(op.fillAlpha);state.strokeAlpha=Number(op.strokeAlpha);
        colors();
        continue;
      case 'setGraphicsBlendMode':
        if(op.mode!=='Normal'&&op.mode!=='Compatible')unsupported('非普通混合模式');
        break;
      case 'setSoftMask':if(op.softMask)unsupported('透明蒙版');break;
      case 'setFillTilingPattern':case 'setStrokeTilingPattern':case 'setStrokeShading':case 'setFillShading':
      case 'paintShading':case 'drawImage':case 'drawInlineImage':case 'drawImageMask':
      case 'beginTransparencyGroup':case 'setQuartzShadow':case 'setTransferFunction':
        unsupported('尚未支持该绘制操作 '+op.type);
    }
    ops.push(op);
  }
  return ops;
}

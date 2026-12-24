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
import { isList, itemAt } from '@mokrew/contracts/field-values';
import { nextDocumentGuid as uid } from './wordIdentifiers.js';
import { wordNodes, type NativeElement } from '../../ast/wordNodes.js';
import { processDiagramLayout } from '@mokrew/document/drawing/process-diagram';

type Entry={text:string;depth:number;shape:string};
type Rect={x:number;y:number;w:number;h:number};
export type LocalDiagramKind='process'|'flow'|'mind';
const styleId='urn:microsoft.com/office/officeart/2005/8/quickstyle/simple1';
const colorId='urn:microsoft.com/office/officeart/2005/8/colors/accent1_2';

export function localDiagramParts(kind:LocalDiagramKind,items:Entry[],drawingId:string,drawingml:string,width:number,height:number){
  if(!['process','flow','mind'].includes(kind)||!isList(items)||items.length<2||items.length>18)
    throw new Error('图示需要 2 至 18 个节点');
  const columns:number[]=[],parents:number[]=[],orders:number[]=[];
  for(const [i,item] of items.entries()){
    if(!item||typeof item.text!=='string'||!item.text.trim()||item.text.length>120||/[\u0000-\u001f]/u.test(item.text)
      ||!Number.isInteger(item.depth)||item.depth<0||item.depth>4||item.depth>columns.length||
      !['roundRect','rect','diamond','ellipse'].includes(item.shape))throw new Error('图示的文字、形状或缩进无效');
    const depth=kind==='mind'?item.depth:0;
    if(kind==='mind'&&i>0&&depth===0)throw new Error('思维导图只能有一个中心主题，其余主题请缩进');
    const parent=depth?itemAt(columns, depth-1): -1;
    orders.push(parents.filter(p=>p===parent).length);
    parents.push(parent);columns[depth]=i;columns.length=depth+1;
  }
  const cache='http://schemas.microsoft.com/office/drawing/2008/diagram';
  const ns=drawingml.replace(/\/main$/u,'/diagram');
  const {node:n,declarations}=wordNodes({a:drawingml,dgm:ns,dsp:cache});
  const layoutId=kind==='process'?processDiagramLayout:'urn:mokrew:layout:'+kind;
  const title=kind==='process'?'SmartArt':kind==='mind'?'思维导图':'流程图';
  const fill=(val:string)=>n('a:solidFill',{},[n('a:srgbClr',{val})]);
  const text=(name:string,value:string)=>n(name,{},[n('a:bodyPr',{anchor:'ctr'}),n('a:lstStyle'),
    n('a:p',{},[n('a:pPr',{algn:'ctr'}),n('a:r',{},[n('a:rPr',{sz:1100},[fill('FFFFFF')]),n('a:t',{},[{kind:'text',value}])])])]);
  const root=uid(),view=uid();
  const nodes=items.map(()=>uid());
  const points=[n('dgm:pt',{modelId:root,type:'doc'},[n('dgm:prSet',{loTypeId:layoutId,qsTypeId:styleId,csTypeId:colorId})]),
    n('dgm:pt',{modelId:view,type:'pres'},[n('dgm:prSet',{presAssocID:root,presName:'diagram'})])];
  const edge=(type:string,srcId:string,destId:string,srcOrd:number,extra={})=>n('dgm:cxn',
    {modelId:uid(),type,srcId,destId,srcOrd,destOrd:0,...extra});
  const edges=[edge('presOf',root,view,0)];
  const boxes:Rect[]=[],shapes:NativeElement[]=[],lines:NativeElement[]=[];
  const depthCount=1+Math.max(...items.map(item=>item.depth));
  let shapeId=1;
  function shape(id:string,geometry:string,r:Rect,paint:string,label?:string){
    const x=Math.round(r.x),y=Math.round(r.y),cx=Math.max(1,Math.round(r.w)),cy=Math.max(1,Math.round(r.h));
    return n('dsp:sp',{modelId:id},[n('dsp:nvSpPr',{},[n('dsp:cNvPr',{id:++shapeId,name:label??'Connector'}),n('dsp:cNvSpPr')]),
      n('dsp:spPr',{},[n('a:xfrm',{},[n('a:off',{x,y}),n('a:ext',{cx,cy})]),n('a:prstGeom',{prst:geometry},[n('a:avLst')]),fill(paint),
        n('a:ln',{},[n('a:noFill')])]),...(label?[text('dsp:txBody',label)]:[])]);
  }
  let modelOrder=0;
  function presentation(association:string,name:string){
    const id=uid();
    points.push(n('dgm:pt',{modelId:id,type:'pres'},[n('dgm:prSet',{presAssocID:association,presName:name})]));
    edges.push(edge('presParOf',view,id,modelOrder++));
    return id;
  }
  function connector(r:Rect,parent:number,transition:string){
    const source=boxes[parent];if(!source)return;
    const left=source.x+source.w,mid=left+(r.x-left)/2;
    const y=source.y+source.h/2,end=r.y+r.h/2;
    const line=(x:number,y:number,w:number,h:number)=>lines.push(shape(presentation(transition,'parTrans'),'rect',{x,y,w,h},'7992A9'));
    line(left,y,mid-left,16600);line(mid,Math.min(y,end),16600,Math.abs(end-y)+16600);
    line(mid,end,r.x-mid,16600);
  }
  for(const [i,entry] of items.entries()){
    const id=itemAt(nodes, i),parent=itemAt(parents, i),link=uid(),par=uid(),sib=uid(),label=uid();
    const attrs={presAssocID:id,presName:'textNode',presStyleLbl:'node1',presStyleIdx:i,presStyleCnt:items.length};
    points.push(n('dgm:pt',{modelId:id},[n('dgm:spPr',{},[n('a:prstGeom',{prst:entry.shape},[n('a:avLst')])]),text('dgm:t',entry.text)]),
      n('dgm:pt',{modelId:par,type:'parTrans',cxnId:link}),n('dgm:pt',{modelId:sib,type:'sibTrans',cxnId:link}),
      n('dgm:pt',{modelId:label,type:'pres'},[n('dgm:prSet',attrs)]));
    edges.push(edge('parOf',nodes[parent]??root,id,itemAt(orders, i),{modelId:link,parTransId:par,sibTransId:sib}),
      edge('presOf',id,label,0),edge('presParOf',view,label,modelOrder++));
    let r:Rect;
    if(kind==='mind'){
      const column=width/depthCount;
      const rows=items.filter(item=>item.depth===entry.depth).length;
      const row=items.slice(0,i).filter(item=>item.depth===entry.depth).length;
      const h=Math.min(480000,height/rows*.76);
      r={x:column*(entry.depth+.06),y:height*(row+.5)/rows-h/2,w:column*.88,h};
      connector(r,parent,par);
    }else{
      const gap=width/items.length;
      r={x:(i+.075)*gap,y:height*.22,w:gap*.85,h:height*.56};
      if(i<items.length-1){
        const arrow=presentation(sib,'sibTrans');
        lines.push(shape(arrow,'rightArrow',{x:r.x+r.w,y:height*.42,w:gap*.15,h:height*.16},'708DA6'));
      }
    }
    boxes.push(r);
    shapes.push(shape(label,entry.shape,r,entry.depth%2?'20786D':i%2?'2E638B':'234972',entry.text));
  }
  const data=n('dgm:dataModel',declarations,[n('dgm:ptLst',{},points),n('dgm:cxnLst',{},edges),n('dgm:bg'),n('dgm:whole'),
    n('dgm:extLst',{},[n('a:ext',{uri:cache},[n('dsp:dataModelExt',{relId:drawingId,minVer:ns})])])]);
  const extent={cx:width,cy:height};
  const drawing=n('dsp:drawing',declarations,[n('dsp:spTree',{},[n('dsp:nvGrpSpPr',{},[n('dsp:cNvPr',{id:1,name:title}),n('dsp:cNvGrpSpPr')]),
    n('dsp:grpSpPr',{},[n('a:xfrm',{},[n('a:off',{x:0,y:0}),n('a:ext',extent),n('a:chOff',{x:0,y:0}),n('a:chExt',extent)])]),...lines,...shapes])]);
  const layout=n('dgm:layoutDef',{...declarations,uniqueId:layoutId},[n('dgm:title',{val:title}),n('dgm:desc',{val:'Mokrew '+kind}),
    n('dgm:layoutNode',{name:'diagram'},[n('dgm:alg',{type:kind==='mind'?'hierRoot':'lin'}),n('dgm:presOf'),n('dgm:constrLst'),n('dgm:ruleLst'),
      n('dgm:forEach',{axis:kind==='mind'?'des':'ch',ptType:'node'},[n('dgm:layoutNode',{name:'textNode',styleLbl:'node1'},
        [n('dgm:alg',{type:'tx'}),n('dgm:shape',{type:'roundRect'}),n('dgm:presOf'),n('dgm:constrLst'),n('dgm:ruleLst')])])])]);
  const quickStyle=n('dgm:styleDef',{...declarations,uniqueId:styleId},[n('dgm:title',{val:'Simple'}),n('dgm:styleLbl',{name:'node1'},[
    n('dgm:style',{},[n('a:lnRef',{idx:1}),n('a:fillRef',{idx:1}),n('a:effectRef',{idx:0}),n('a:fontRef',{idx:'minor'})])])]);
  const colors=n('dgm:colorsDef',{...declarations,uniqueId:colorId},[n('dgm:title',{val:'Blue'}),n('dgm:styleLbl',{name:'node1'},[
    n('dgm:fillClrLst',{meth:'repeat'},[n('a:srgbClr',{val:'234972'})]),...['lin','effect','txLin','txFill','txEffect'].map(k=>n('dgm:'+k+'ClrLst'))])]);
  return {data,drawing,layout,quickStyle,colors};
}

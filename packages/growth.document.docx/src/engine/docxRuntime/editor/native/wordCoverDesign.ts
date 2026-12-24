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
import { coverDesigns } from '@mokrew/docx-shared/cover-pages';
import { OOXML_NAMESPACE as ns, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';
import { wordNodes, type NativeElement } from '../../ast/wordNodes.js';
import { drawingGeometry, wordDrawingFrame } from './wordDrawingFrame.js';
import { createParagraph, nextNumericId } from './wordDocumentEditor.part05.js';

type Area={width:number;height:number;left:number;top:number};
type Context=Parameters<typeof createParagraph>[0];
type Design=(typeof coverDesigns)[number];

export function coverArea(layout:{width:number;height:number;margins:{top:number;bottom:number;left:number;right:number};gutter?:number;rightToLeftGutter?:boolean}):Area {
  const {margins,gutter=0}=layout;
  const top=Math.abs(margins.top),left=Math.max(0,margins.left)+(layout.rightToLeftGutter?0:gutter);
  const width=layout.width-Math.max(0,margins.left)-Math.max(0,margins.right)-gutter;
  const height=layout.height-top-Math.abs(margins.bottom);
  if (![left,top,width,height].every(Number.isFinite) || width<120 || height<200)
    throw new Error('请先调整首页大小和页边距，给封面留出足够空间。');
  return {left,top,width,height};
}

// Group the decoration in a single locked background. The text remains in
// ordinary Word paragraphs, with a native vertical text box when required.
export function buildCover(context:Context,design:Design,area:Area,occupied:Set<string>){
  const strict=context.wordNamespace===ns.strictWordprocessingml;
  const {node,declarations}=wordNodes({
    w:context.wordNamespace,wp:strict?ns.strictWordprocessingDrawing:ns.wordprocessingDrawing,
    a:strict?ns.strictDrawingml:ns.drawingml,wpg:ns.wordprocessingGroup,wsh:ns.wordprocessingShape,mc:ns.markupCompatibility,
  });
  const id=()=>{
    const next=nextNumericId(occupied,1);
    occupied.add(next);
    return next;
  };
  const sx=area.width/520,sy=area.height/720;
  const unit=Math.min(sx,sy);
  const emu=(pt:number)=>Math.round(pt*12700);
  const paragraph=(runs:Parameters<typeof createParagraph>[1],properties:Parameters<typeof createParagraph>[2])=>
    createParagraph(context,runs,properties,undefined);
  const anchor=paragraph([],{spaceBefore:0,spaceAfter:0,lineRule:'exact',lineSpacing:8});
  const add=(name:string,position:Area,object:NativeElement,background=false)=>{
    const frame=wordDrawingFrame(node,{placement:'floating',horizontalOffset:position.left,verticalOffset:position.top},
      emu(position.width),emu(position.height),[
        node('wp:docPr',{id:id(),name}),
        node('a:graphic',{},[node('a:graphicData',{uri:object.name.namespaceUri},[object])]),
      ]);
    for(const [key,value] of Object.entries(background?{behindDoc:'1',locked:'1'}:{relativeHeight:'1'}))
      setOoxmlAttribute(frame,ooxmlName('',key,''),value);
    anchor.children.push(node('w:r',{},[node('w:drawing',{...declarations,'mc:Ignorable':'wsh wpg'},[frame])]));
  };
  const box=(x:number,y:number,w:number,h:number)=>node('a:xfrm',{},[
    node('a:off',{x,y}),node('a:ext',{cx:w,cy:h}),
  ]);
  const view=box(0,0,emu(area.width),emu(area.height));
  view.children.push(node('a:chOff',{x:0,y:0}),node('a:chExt',{cx:520000,cy:720000}));
  const members=design.art.map(({x,y,w,h,shape,color},i)=>node('wsh:wsp',{},[
    node('wsh:cNvPr',{id:id(),name:design.name+' '+(i+1)}),node('wsh:cNvSpPr'),
    node('wsh:spPr',{},[
      box(x*1000,y*1000,w*1000,h*1000),node('a:prstGeom',{prst:shape},[node('a:avLst')]),
      node('a:solidFill',{},[node('a:srgbClr',{val:color})]),node('a:ln',{},[node('a:noFill')]),
    ]),
    node('wsh:bodyPr'),
  ]));
  add(design.name,area,node('wpg:wgp',{},[
    node('wpg:cNvGrpSpPr',{},[node('a:grpSpLocks',{noSelect:1,noMove:1,noUngrp:1})]),
    node('wpg:grpSpPr',{},[view]),...members,
  ]),true);
  const paragraphs=[anchor];
  let bottom=8;
  for(const [index,line] of design.lines.entries()){
    const size=Math.max(8,Math.round(line.size*unit*2)/2);
    const runs=[{text:line.text,fontSize:size,bold:index===0,color:line.color}];
    if(line.vertical){
      const width=sx*90,height=sy*510;
      const content=paragraph(runs,{spaceBefore:0,spaceAfter:0});
      add(design.name+' · '+line.text,{left:area.left+sx*line.x,top:area.top+sy*line.y,width,height},
        node('wsh:wsp',{},[
          node('wsh:cNvSpPr',{txBox:1}),
          node('wsh:spPr',{},[...drawingGeometry(node,emu(width),emu(height)),node('a:noFill'),node('a:ln',{},[node('a:noFill')])]),
          node('wsh:txbx',{},[node('w:txbxContent',{},[content])]),
          node('wsh:bodyPr',{vert:'eaVert',anchor:'ctr',lIns:0,rIns:0,tIns:0,bIns:0},[node('a:noAutofit')]),
        ]));
      continue;
    }
    const y=sy*line.y,lineSpacing=size*1.34;
    paragraphs.push(paragraph(runs,{spaceBefore:Math.max(0,y-bottom),spaceAfter:0,
      leftIndent:sx*line.x,lineRule:'exact',lineSpacing,alignment:'left'}));
    bottom=y+lineSpacing;
  }
  return paragraphs;
}

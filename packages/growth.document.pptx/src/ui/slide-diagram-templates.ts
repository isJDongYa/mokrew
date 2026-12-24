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
import type { SlideCommand } from './slide-command.js';
import { itemAt } from '@mokrew/contracts/field-values';
import type { Caption } from '@mokrew/workbench/ui/values';

type Box = { x:number; y:number; width:number; height:number };
type Kind = 'flow' | 'mind';
type GraphNode = { title:Caption; bounds:Box; preset:string; main:boolean };

// These are ordinary DrawingML objects so they use the same text editing,
// connection-site snapping and object history as individually drawn shapes.
export function slideDrawingTemplate(kind:Kind, slideId:string, nextId:string, available:Box, size:Box,
  label:(caption:Caption)=>string) {
  const flow = kind === 'flow';
  const area = available.height < size.height * (flow ? .11 : .24)
    ? { ...available, y:Math.round(size.height * .29), height:Math.round(size.height * .42) } : available;
  const nodeWidth = Math.round(area.width * .25);
  const nodeHeight = Math.round(Math.min(area.height * (flow ? .88 : .39),size.height * .117));
  const nodes:GraphNode[] = [];
  const place = (title:Caption,x:number,y:number,preset='roundRect',main=false) =>
    nodes.push({title,preset,main,bounds:{x:Math.round(area.x+x*(area.width-nodeWidth)),
      y:Math.round(area.y+y*(area.height-nodeHeight)),width:nodeWidth,height:nodeHeight}});
  if (flow) {
    place(['开始','Start'],0,.5,'flowChartTerminator');
    place(['处理','Process'],.5,.5,'flowChartProcess',true);
    place(['结束','Finish'],1,.5,'flowChartTerminator');
  } else {
    place(['中心主题','Main topic'],.5,.5,'roundRect',true);
    place(['分支一','Topic 1'],1,0);
    place(['分支二','Topic 2'],1,1);
    place(['分支三','Topic 3'],0,1);
    place(['分支四','Topic 4'],0,0);
  }
  const id = (index:number)=>String(Number(nextId)+index);
  const commands:SlideCommand[] = [];
  nodes.forEach(({bounds,title,preset,main},i) => {
    const target={slideId,shapeId:id(i)},text=label(title);
    const color=main?'#245778':'#E7F3F4';
    commands.push({kind:'presentation.addShape',...target,preset,name:text,fill:{color},
      line:{color:'#2E677D',width:1},bounds,text},
    {kind:'presentation.setShapeText',...target,paragraphs:[
      {alignment:'center',runs:[{text,color:main?'#FFFFFF':'#19425D',fontSize:Math.max(8,Math.min(18,Math.floor(nodeHeight/32000))),bold:main}]},
    ]},
    {kind:'presentation.setTextBoxProperties',...target,
      properties:{anchor:'middle',leftInset:3,rightInset:3,topInset:0,bottomInset:0,wrap:'square'}});
  });
  for(let i=1;i<nodes.length;i++){
    const source=flow?i-1:0;
    const a=itemAt(nodes, source).bounds,b=itemAt(nodes, i).bounds;
    const left=b.x<a.x;
    const x1=a.x+(left?0:a.width),x2=b.x+(left?b.width:0);
    const y1=a.y+Math.round(a.height/2),y2=b.y+Math.round(b.height/2);
    commands.push({kind:'presentation.addConnector',slideId,shapeId:id(nodes.length+i-1),preset:'straightConnector1',
      startConnection:{shapeId:id(source),index:left?1:3},endConnection:{shapeId:id(i),index:left?3:1},
      flipHorizontal:left,flipVertical:y2<y1,
      bounds:{x:Math.min(x1,x2),y:Math.min(y1,y2),width:Math.max(1,Math.abs(x2-x1)),height:Math.max(1,Math.abs(y2-y1))},
      line:{color:'#2E677D',width:1.5,...(flow?{tailEnd:{type:'triangle'}}:{})}});
  }
  return {kind:'document.batch',commands};
}

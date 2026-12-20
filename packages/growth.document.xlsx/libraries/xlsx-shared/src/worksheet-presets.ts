import { resolveDrawingShapeGeometry,type GeometryDefinition,type Guide } from '@mokrew/document/drawing/shape-geometry-core';
import { drawingShapePresets } from '@mokrew/document/drawing/shapePresets';

// Spreadsheet geometry updates from the public DrawingML example attachment,
// ISO/IEC 29500-1:2026 Annex E. Keep the earlier shared DML set unchanged.
const guide=(name:string,formula:string)=>({name,formula});
const site=(angle:string,x:string,y:string)=>({angle,position:{x,y}});
const upArrow:GeometryDefinition={
  adjustments:[guide('adj1','val 50000'),guide('adj2','val 50000')],
  guides:[
    guide('maxAdj2','*/ 100000 h ss'),guide('a1','pin 0 adj1 100000'),guide('a2','pin 0 adj2 maxAdj2'),
    guide('dy2','*/ ss a2 100000'),guide('y2','+- t dy2 0'),guide('dx1','*/ w a1 200000'),
    guide('x1','+- hc 0 dx1'),guide('x2','+- hc dx1 0'),guide('dy1','*/ x1 dy2 wd2'),guide('y1','+- y2 0 dy1'),
  ],
  handles:[
    {kind:'xy',position:{x:'x1',y:'b'},limits:{gdRefX:'adj1',minX:'0',maxX:'100000'}},
    {kind:'xy',position:{x:'l',y:'y2'},limits:{gdRefY:'adj2',minY:'0',maxY:'maxAdj2'}},
  ],
  connections:[site('3cd4','hc','t'),site('cd2','l','y2'),site('cd4','hc','b'),site('0','r','y2')],
  textRectangle:{l:'x1',t:'y1',r:'x2',b:'b'},
  paths:[{commands:[
    ...[['l','y2'],['hc','t'],['r','y2'],['x2','y2'],['x2','b'],['x1','b'],['x1','y2']]
      .map(([x,y],i)=>({kind:i?'lnTo':'moveTo',points:[{x:x!,y:y!}]})),
    {kind:'close',points:[]},
  ]}],
};

function rectangularCallout(base:GeometryDefinition){
  return {...base,guides:base.guides.flatMap(g=>{
    const name=g.name;
    if(!['xl','xr','yt','yb'].includes(name))return [g];
    const edge=name[1]!,p=name+'prep',delta=name+'comp';
    return [guide(p,g.formula),guide(delta,'+- '+p+' 0 '+edge),
      guide(name,'?: '+delta+' '+(['l','t'].includes(edge)?edge+' '+p:p+' '+edge))];
  })};
}

function ellipseCallout(base:GeometryDefinition){
  return {...base,guides:base.guides.flatMap(g=>g.name==='dx2'?[
    guide('dxEdge','cos wd2 pang'),guide('dyEdge','sin hd2 pang'),
    guide('xEdge','+- hc dxEdge 0'),guide('yEdge','+- vc dyEdge 0'),
    guide('posMag','mod dxPos dyPos 0'),guide('edgeMag','mod dxEdge dyEdge 0'),
    guide('ahInside','+- edgeMag 0 posMag'),guide('xTip','?: ahInside xEdge xPos'),guide('yTip','?: ahInside yEdge yPos'),g,
  ]:[g]),
  connections:[site('0','r','vc'),site('cd4','hc','b'),site('pang','xTip','yTip'),site('cd2','l','vc'),site('3cd4','hc','t')],
  paths:base.paths.map(path=>({...path,commands:path.commands.map(c=>({...c,points:c.points.map(p=>
    p.x==='xPos'&&p.y==='yPos'?{x:'xTip',y:'yTip'}:p)}))}))};
}
const circular=drawingShapePresets.circularArrow!;
const revised=new Map<string,GeometryDefinition>([
  ['upArrow',upArrow],
  ['circularArrow',{...circular,guides:circular.guides.map(g=>g.name==='a5'?guide('a5','pin 2 adj5 25000'):g)}],
  ['wedgeRectCallout',rectangularCallout(drawingShapePresets.wedgeRectCallout!)],
  ['wedgeRoundRectCallout',rectangularCallout(drawingShapePresets.wedgeRoundRectCallout!)],
  ['wedgeEllipseCallout',ellipseCallout(drawingShapePresets.wedgeEllipseCallout!)],
]);

export function resolveWorksheetShapeGeometry(preset:string,width:number,height:number,adjustments:Guide[]=[]){
  return resolveDrawingShapeGeometry({kind:'preset',preset,source:revised.get(preset),adjustments},width,height);
}

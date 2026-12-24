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
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import type {
  PdfMatrix as Matrix, PdfPreviewPageSnapshot, PdfRenderOpSnapshot, PdfTextItemSnapshot,
} from './engine/pdfRuntime/pdfTypes.js';
type Box={x:number;y:number;width:number;height:number};
type Graphic={matrix:Matrix;fill:string;stroke:string;lineWidth:number;dash:boolean;effect?:string};
type Stroke = { color: string; width: number };
type Item = { index: number; bounds: Box } & (
  | { kind: 'text'; text: string; color: string; font?: string; fontSize: number; selection?: PdfTextItemSnapshot['astSelection'] }
  | { kind: 'picture'; resourceId: string }
  | { kind: 'rectangle'; fill: { kind: 'none' } | { color: string }; line: { kind: 'none' } | Stroke }
  | { kind: 'line'; line: Stroke; flipHorizontal: boolean; flipVertical: boolean }
  | { kind: 'raster'; end: number; reason: string; base64?: string }
  | { kind: 'page'; reason: string }
);
type Omitted = { index: number; end: number; reason: 'no-visible-pixels' };
type SlideObjects = { objects: Item[]; omitted: Omitted[] };
function isMatrix(value: number[] | undefined): value is Matrix {
  return value?.length === 6 && value.every(Number.isFinite);
}
const paints=new Set(['fill','stroke','fillStroke','showGlyphRun','paintShading','drawImage','drawImageMask','drawInlineImage']);
const colour=(value:number[])=>'#'+value.map(v=>Math.round(Math.max(0,Math.min(1,v))*255).toString(16).padStart(2,'0')).join('');
const axis=([a,b,c,d]:Matrix)=>a>0&&d>0&&Math.abs(b)+Math.abs(c)<1e-6;
function multiply([a,b,c,d,e,f]:Matrix,[g,h,i,j,k,l]:Matrix):Matrix {
  return [a*g+c*h,b*g+d*h,a*i+c*j,b*i+d*j,a*k+c*l+e,b*k+d*l+f];
}

// Paint indices are produced during AST interpretation before logical reading
// order or text joining. Sharing a physical resource never joins its placements.
export async function slideObjects(
  page: Pick<PdfPreviewPageSnapshot, 'renderOps' | 'textItems' | 'width' | 'height'>,
  signal: AbortSignal,
  render: (ops: PdfRenderOpSnapshot[]) => Promise<{ bounds: Box; base64: string } | undefined>,
): Promise<SlideObjects> {
  const ops=page.renderOps;
  const labels=new Map<number,PdfTextItemSnapshot>();
  for(const text of page.textItems)if(text.paintIndex!==undefined&&Number.isInteger(text.paintIndex))labels.set(text.paintIndex,text);
  const objects:Item[]=[],omitted:Omitted[]=[];
  const width=page.width,height=page.height;
  const paper={x:0,y:0,width,height};
  const whole=(reason:string):SlideObjects=>({objects:[{kind:'page',index:0,bounds:paper,reason}],omitted:[]});
  if(ops.some(op=>['setGraphicsBlendMode','beginTransparencyGroup','setSoftMask'].includes(op.type)||
    op.type==='showGlyphRun'&&op.renderingMode>=4))return whole('dependent-compositing');
  let state:Graphic={matrix:[1,0,0,1,0,0],fill:'#000000',stroke:'#000000',lineWidth:1,dash:false};
  const stack:Graphic[]=[];
  let path:PdfRenderOpSnapshot[]=[];
  const point=(x:number,y:number)=>{
    const [a,b,c,d,e,f]=state.matrix;
    return {x:a*x+c*y+e,y:height-(b*x+d*y+f)};
  };
  const rect=(x:number,y:number,w:number,h:number)=>{
    const p=point(x,y),q=point(x+w,y+h);
    return {x:Math.min(p.x,q.x),y:Math.min(p.y,q.y),width:Math.abs(p.x-q.x),height:Math.abs(p.y-q.y)};
  };
  for(const [index,op] of ops.entries()){
    signal.throwIfAborted();
    const kind=op.type;
    switch(kind){
      case 'save':stack.push({...state});continue;
      case 'restore':state=stack.pop()??state;continue;
      case 'transform':
        if (!isMatrix(op.matrix)) return whole('invalid-transform');
        state.matrix=multiply(state.matrix,op.matrix);
        continue;
      case 'beginPath':case 'endPath':path=[];continue;
      case 'setFillColor':state.fill=colour(op.color);continue;
      case 'setStrokeColor':state.stroke=colour(op.color);continue;
      case 'setLineWidth':state.lineWidth=op.width;continue;
      case 'setDash':state.dash=op.dashArray.length>0;continue;
      case 'moveTo':case 'lineTo':case 'curveTo':case 'rectangle':case 'closePath':path.push(op);continue;
      case 'clip':case 'setGraphicsAlpha':case 'setQuartzShadow':case 'setFillTilingPattern':
      case 'setStrokeTilingPattern':case 'setFillShading':case 'setStrokeShading':state.effect=kind;continue;
    }
    if(!paints.has(kind))continue;
    const run=labels.get(index);
    let item:Item|undefined;
    const stroke={color:state.stroke,width:Math.max(.1,state.lineWidth*Math.hypot(state.matrix[0],state.matrix[1]))};
    if(!state.effect){
      if(kind==='showGlyphRun'&&op.renderingMode===0&&run&&run.text.trim()&&isMatrix(run.transform)&&axis(run.transform)&&run.width>0&&run.height>0){
        item={index,kind:'text',bounds:{x:run.x,y:height-run.y-run.height,width:run.width,height:run.height},
          text:run.text,color:state.fill,...optionalField('font', run.fontName),fontSize:run.height,selection:run.astSelection};
      }else if(kind==='drawImage'&&axis(state.matrix)&&op.resourceId){
        item={index,kind:'picture',bounds:rect(0,0,1,1),resourceId:op.resourceId};
      }else if(['fill','stroke','fillStroke'].includes(kind)&&axis(state.matrix)&&!state.dash){
        const first=itemAt(path, 0),last=itemAt(path, 1);
        if(path.length===1&&first.type==='rectangle'){
          item={index,kind:'rectangle',bounds:rect(first.x,first.y,first.width,first.height),
            fill:kind==='stroke'?{kind:'none'}:{color:state.fill},line:kind==='fill'?{kind:'none'}:stroke};
        }else if(kind==='stroke'&&path.length===2&&first.type==='moveTo'&&last.type==='lineTo'){
          const a=point(first.x,first.y),b=point(last.x,last.y);
          item={index,kind:'line',bounds:rect(first.x,first.y,last.x-first.x,last.y-first.y),
            line:stroke,flipHorizontal:a.x>b.x,flipVertical:a.y>b.y};
        }
      }
    }
    if(['fill','fillStroke','stroke'].includes(kind))path=[];
    if(item){
      const {x,y,width:w,height:h}=item.bounds;
      if(x>=-.01&&y>=-.01&&x+w<=width+.01&&y+h<=height+.01){
        objects.push(item);
        continue;
      }
    }
    const reason=state.effect??(item?'page-boundary':kind==='showGlyphRun'?'unsupported-glyph-placement':
      kind==='drawImage'?'affine-image':kind==='stroke'&&state.dash?'dashed-stroke':'complex-'+kind);
    const prior=objects.at(-1);
    if(prior?.kind==='raster'&&prior.reason===reason)prior.end=index;
    else objects.push({index,end:index,kind:'raster',bounds:paper,reason});
  }
  if(objects.length>600||objects.filter(item=>item.kind==='raster').length>32)return whole('object-limit');
  let bytes=0;
  const resolved:Item[]=[];
  for(const item of objects){
    if(item.kind!=='raster'){resolved.push(item);continue}
    // Replay state and clipping, painting only the contiguous unsupported group.
    // Never take a crop of the composite page, which would duplicate nearby text.
    const opsForLayer=ops.filter((op,i)=>!paints.has(op.type)||i>=item.index&&i<=item.end);
    const layer=await render(opsForLayer);
    signal.throwIfAborted();
    if(!layer){omitted.push({index:item.index,end:item.end,reason:'no-visible-pixels'});continue}
    if((bytes+=layer.base64.length)>64*1024*1024)throw new RangeError('图像回退区域超过 48 MiB，请缩小转换范围。');
    resolved.push({...item,...layer});
  }
  return {objects:resolved,omitted};
}

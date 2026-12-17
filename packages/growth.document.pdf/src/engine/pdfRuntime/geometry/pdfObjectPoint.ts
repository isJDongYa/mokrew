import { invertPdfMatrix } from './pdfGeometry.js';

type Point = readonly [number,number];
type Matrix = [number,number,number,number,number,number];
type Clip = { points:number[]; matrix:Matrix; rule:'evenodd'|'nonzero' };
type Stroke = { width:number; cap:number; join:number; miter:number; dash:number[]; phase:number };
type Path = { points:number[]; matrix:Matrix; clips:Clip[]; fill?:Clip['rule']; stroke?:Stroke };
type Image = { transform:Matrix; opacity?:number; hitClips?:Clip[]|null };

export type PdfObjectHitContext = Pick<CanvasRenderingContext2D,
  'save'|'restore'|'resetTransform'|'beginPath'|'moveTo'|'lineTo'|'bezierCurveTo'|'closePath'|
  'lineWidth'|'lineJoin'|'lineCap'|'miterLimit'|'lineDashOffset'|'setLineDash'> & {
    isPointInPath(x:number,y:number,rule:Clip['rule']):boolean;
    isPointInStroke(x:number,y:number):boolean;
  };

function local([x,y]:Point,matrix:Matrix):Point|undefined {
  const inverse=invertPdfMatrix(matrix);
  if(!inverse)return;
  const [a,b,c,d,e,f]=inverse;
  const u=a!*x+c!*y+e!,v=b!*x+d!*y+f!;
  if(Number.isFinite(u) && Number.isFinite(v))return [u,v];
}

// The interpreter records the same compact paths for the screen and the AST.
// Work in each path's local coordinates, including under shear or anisotropic scale.
function replay(context:PdfObjectHitContext,points:number[]) {
  context.beginPath();
  for(let i=0;i<points.length;){
    switch(points[i++]) {
      case 0: context.moveTo(points[i++]!,points[i++]!); break;
      case 1: context.lineTo(points[i++]!,points[i++]!); break;
      case 2: context.bezierCurveTo(points[i++]!,points[i++]!,points[i++]!,points[i++]!,points[i++]!,points[i++]!); break;
      case 3: context.closePath(); break;
      default: return false;
    }
  }
  return points.length>0;
}

const caps=['butt','round','square'] as const;
const joins=['miter','round','bevel'] as const;

export function pdfObjectPoint(context:PdfObjectHitContext,point:Point,item:Path|Image) {
  const clips='transform' in item ? item.hitClips : item.clips;
  if(clips===null)return false;
  context.save();
  try {
    context.resetTransform();
    for(const clip of clips??[]) {
      const p=local(point,clip.matrix);
      if(!p || !replay(context,clip.points) || !context.isPointInPath(p[0],p[1],clip.rule))return false;
    }
    if('transform' in item) {
      const p=local(point,item.transform);
      return !!p && (item.opacity??1)>0 && p[0]>=0 && p[1]>=0 && p[0]<=1 && p[1]<=1;
    }
    const p=local(point,item.matrix);
    if(!p || !replay(context,item.points))return false;
    if(item.fill && context.isPointInPath(p[0],p[1],item.fill))return true;
    const stroke=item.stroke;
    if(!stroke)return false;
    const [a,b,c,d]=item.matrix;
    context.lineWidth=stroke.width || 1/Math.max(.01,Math.hypot(a,b),Math.hypot(c,d));
    context.lineCap=caps[stroke.cap]??'butt';
    context.lineJoin=joins[stroke.join]??'miter';
    context.miterLimit=stroke.miter||10;
    context.setLineDash(stroke.dash);
    context.lineDashOffset=stroke.phase||0;
    return context.isPointInStroke(p[0],p[1]);
  } finally { context.restore(); }
}

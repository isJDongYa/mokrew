import { unchangedImageTile } from './engine/pdfRuntime/document/pdfImageImpact.js';
import type { DocumentTarget,DocumentFields } from '@mokrew/contracts/document-engine';
import { documentTarget,type TargetDecision } from '@mokrew/document/native';
import { pdfPageSurfaceTransforms } from './engine/pdfRuntime/geometry/pdfPageGeometry.js';

// Unknown targets follow the file. A target name alone cannot override a
// declared font, transparency group, permission or annotation print flag.
export function pdfPolicy(target:Readonly<DocumentTarget>):readonly TargetDecision[] {
  return [
    {rule:'coordinates',behavior:'page-user-space',basis:'document'},
    {rule:'appearance',behavior:target.purpose==='print'?'print-flags':'view-flags',basis:'standard'},
    {rule:'embedded-font',behavior:'use-declared-font-program',basis:'document'},
    {rule:'missing-font',behavior:'resolve-local-substitute-with-diagnostics',basis:'standard'},
    {rule:'transparency',behavior:'honor-group-isolation-and-soft-mask',basis:'document'},
    {rule:'writer',behavior:'revision-and-permission-preflight',basis:'standard'},
  ];
}
export type Tile={x:number;y:number;width:number;height:number};
type TileContent={
  transforms:ReturnType<typeof pdfPageSurfaceTransforms>;bytes:Uint8Array;
  extent:Tile;bitmap:{width:number;height:number};composition:'page'|'tile';
};
export function displayRequest(request:DocumentFields,pages:number) {
  const target=documentTarget(request.target);
  if(target.purpose!=='display'||request.print||request.printBox)
    throw new TypeError('页面图块需要显示目标');
  const page=request.page,scale=request.scale;
  if(typeof page!=='number'||!Number.isSafeInteger(page)||page<1||page>pages)
    throw new RangeError('PDF 图块页码无效');
  if(typeof scale!=='number'||!Number.isFinite(scale)||scale<.01||scale>16)
    throw new RangeError('PDF 图块缩放无效');
  const box=request.tile as Tile|undefined;
  if(!box||![box.x,box.y,box.width,box.height].every(Number.isSafeInteger)
    ||box.x<0||box.y<0||box.width<1||box.height<1||box.width*box.height>4194304)
    throw new RangeError('PDF 图块超出绘制范围');
  return {target,page,scale,tile:{x:box.x,y:box.y,width:box.width,height:box.height}};
}
export function displayGeometry(page:DocumentFields,bitmap:{width:number;height:number},tile:Tile,scale:number) {
  const {x,y,width,height}=tile;
  if(!Number.isSafeInteger(bitmap.width)||!Number.isSafeInteger(bitmap.height)
      ||x+width>bitmap.width||y+height>bitmap.height)throw new RangeError('PDF 图块超出页面');
  const transforms=pdfPageSurfaceTransforms(page,Number(page.width)*scale,Number(page.height)*scale,undefined,-x,-y);
  const composite=Array.isArray(page.renderOps)&&page.renderOps.some(op=>op?.type==='beginTransparencyGroup'||op?.type==='setSoftMask');
  const complete=x===0&&y===0&&width===bitmap.width&&height===bitmap.height;
  // Keep backdrop-dependent operations together. Never silently render an
  // oversized backdrop as an independent partial surface.
  if(composite && bitmap.width*bitmap.height>16777216)
    throw new RangeError('透明组需要整页合成，请减小显示比例。');
  return {bitmap,transforms,extent:tile,composition:composite||complete?'page' as const:'tile' as const};
}

// Cache one bounded, detached tile per open document. Track the last request
// separately so a slow completion cannot publish into a different target.
export class PdfDisplayCache {
  private readonly active=new WeakMap<object,{key:string;root:object;data?:TileContent}>();
  async read(source:object,root:object,key:string,load:()=>Promise<TileContent>,check:()=>void,page?:number) {
    check();
    const prior=this.active.get(source);
    if(prior?.root===root&&prior.key===key&&prior.data)return {...structuredClone(prior.data),cacheHit:true};
    if(page!==undefined && prior?.data?.composition==='tile' && prior.key===key
        && unchangedImageTile(prior.root,root,page,prior.data.transforms.userToSurface,
          prior.data.extent.width,prior.data.extent.height)){
      this.active.set(source,{...prior,root});
      return {...structuredClone(prior.data),cacheHit:true};
    }
    const slot={key,root};
    this.active.set(source,slot);
    const result=await load();
    check();
    if(this.active.get(source)===slot)this.active.set(source,{...slot,data:structuredClone(result)});
    return {...result,cacheHit:false};
  }
}

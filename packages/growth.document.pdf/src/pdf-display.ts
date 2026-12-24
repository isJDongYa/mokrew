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
import { shape, finite } from '@mokrew/contracts/response-checks';
import { isList, isObject } from '@mokrew/contracts/field-values';
import { unchangedImageTile } from './engine/pdfRuntime/document/pdfImageImpact.js';
import type { DocumentTarget,DocumentFields } from '@mokrew/contracts/document-engine';
import { documentTarget } from '@mokrew/contracts/document-review';
import { type TargetDecision } from '@mokrew/document/native';
import { readPdfPageGeometry, pdfPageSurfaceTransforms } from './engine/pdfRuntime/geometry/pdfPageGeometry.js';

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
// Local, independently verified display overrides. Match all target axes.
// Descriptors are installed by the format owner, never by an open document
// or a preview request. Do not override embedded programs or write policy.
export type PdfDisplayProfile = Readonly<{
  target: DocumentTarget;
  evidence: string;
  missingFont?: 'reject-substitution';
  transparency?: 'compose-page';
  output?: 'transparent-paper';
}>;

export function pdfDisplayProfiles(profiles: readonly PdfDisplayProfile[]) {
  const rules = new Map<string, PdfDisplayProfile>();
  for (const entry of profiles) {
    const target=documentTarget(entry.target);
    const key=JSON.stringify(target);
    if (target.purpose!=='display' || target.product==='standard' || !entry.evidence?.trim() || rules.has(key)
      || entry.missingFont && entry.missingFont!=='reject-substitution'
      || entry.transparency && entry.transparency!=='compose-page'
      || entry.output && entry.output!=='transparent-paper')
      throw new TypeError('PDF 显示目标规则无效');
    rules.set(key,Object.freeze({...entry,target}));
  }
  const resolve=(target:Readonly<DocumentTarget>)=>rules.get(JSON.stringify(documentTarget(target)));
  function policy(target:Readonly<DocumentTarget>) {
    const profile=resolve(target);
    const defaults=pdfPolicy(target);
    if (!profile) return defaults;
    const decisions=defaults.slice();
    for (const [rule,behavior] of [['missing-font',profile.missingFont],['transparency',profile.transparency],
      ['output',profile.output]] as const) {
      if (!behavior) continue;
      const index=decisions.findIndex(r=>r.rule===rule);
      decisions[index===-1?decisions.length:index]={rule,behavior,basis:'observed',evidence:profile.evidence};
    }
    return decisions;
  }
  return {resolve,policy};
}

export type Tile={x:number;y:number;width:number;height:number};
type TileContent={
  transforms:ReturnType<typeof pdfPageSurfaceTransforms>;bytes:Uint8Array;
  extent:Tile;bitmap:{width:number;height:number};composition:'page'|'tile';
};
const validTile=shape({x:finite,y:finite,width:finite,height:finite});
export function displayRequest(request:DocumentFields,pages:number) {
  const target=documentTarget(request.target);
  if(target.purpose!=='display'||request.print||request.printBox)
    throw new TypeError('页面图块需要显示目标');
  const page=request.page,scale=request.scale;
  if(typeof page!=='number'||!Number.isSafeInteger(page)||page<1||page>pages)
    throw new RangeError('PDF 图块页码无效');
  if(typeof scale!=='number'||!Number.isFinite(scale)||scale<.01||scale>16)
    throw new RangeError('PDF 图块缩放无效');
  const box=request.tile;
  if(!validTile(box)||![box.x,box.y,box.width,box.height].every(Number.isSafeInteger)
    ||box.x<0||box.y<0||box.width<1||box.height<1||box.width*box.height>4194304)
    throw new RangeError('PDF 图块超出绘制范围');
  return {target,page,scale,tile:{x:box.x,y:box.y,width:box.width,height:box.height}};
}
export function displayGeometry(page:DocumentFields,bitmap:{width:number;height:number},tile:Tile,scale:number,profile?:PdfDisplayProfile) {
  const {x,y,width,height}=tile;
  if(!Number.isSafeInteger(bitmap.width)||!Number.isSafeInteger(bitmap.height)
      ||x+width>bitmap.width||y+height>bitmap.height)throw new RangeError('PDF 图块超出页面');
  const transforms=pdfPageSurfaceTransforms(readPdfPageGeometry(page),Number(page.width)*scale,Number(page.height)*scale,undefined,-x,-y);
  if (profile?.missingFont && isList(page.textItems)
    && page.textItems.some(item=>isObject(item)&&item.fontSource==='system-substitute'))
    throw new Error('当前 PDF 显示目标不允许替代字体。');
  const composite=profile?.transparency==='compose-page'||isList(page.renderOps)&&page.renderOps.some(op=>isObject(op)&&(op.type==='beginTransparencyGroup'||op.type==='setSoftMask'));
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

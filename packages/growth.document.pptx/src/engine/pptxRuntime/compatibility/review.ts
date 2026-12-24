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
import { itemAt } from '@mokrew/contracts/field-values';
import { createHash } from 'node:crypto';
import type { CompatibilityIssue, TargetDecision } from '@mokrew/contracts/document-engine';
import type { ReviewContext, ReviewResult } from '@mokrew/document/native';
import { localFontGeneration } from '../render/localFonts.js';
import { slideRenderOptions, type SlideRules } from './profiles.js';
import { renderPage } from '../render/pageRaster.js';
import { chartSourceOwners } from '../ast/chartSharing.js';

import type { PresentationSnapshot, PresentationSlide, PresentationDrawing } from '../presentationTypes.js';
type Draft = {ast: PresentationSnapshot; sourceEntries: ReadonlyMap<string,Uint8Array>};
type Owner = {slide:PresentationSlide; shape?:PresentationDrawing; id:string};
type Context = {
  draft:Draft; version:string; rules?: SlideRules; canvas:boolean;
  restricted:boolean; hidden:boolean; writable:boolean;
};

function scope(deck:PresentationSnapshot['presentation'], object:string|undefined, hidden:boolean) {
  const owners:Owner[]=[];
  let matched=0;
  for(const slide of deck.slides) {
    if(!hidden && slide.hidden) continue;
    const page='pptx:slide:'+slide.id;
    const selected=page===object;
    if(selected) matched++;
    if(!object || selected) owners.push({id:page,slide});
    function visit(shape:PresentationDrawing, inside:boolean) {
      const id=shape.meta?.nodeId ?? 'pptx:shape:'+slide.id+':'+shape.id;
      if(id===object) matched++;
      const include=inside || object===id;
      if(include) owners.push({id,slide,shape});
      for(const child of shape.children??[]) visit(child,include);
    }
    for(const shape of slide.elements) visit(shape,!object || selected);
  }
  if(object && matched!==1) throw new Error('幻灯片或形状不可用，请重新读取授权范围内的 AST 标识。');
  return owners;
}

function containsMath(shape:PresentationDrawing) {
  const math=(body?:{paragraphs?:readonly {runs?: readonly {math?:object}[]}[]})=>body?.paragraphs?.some(p=>p.runs?.some(run=>run.math));
  return math(shape.textBody) || shape.rows?.some(row=>row.cells?.some(cell=>math(cell.textBody)));
}

// A read-only view of the current root. No source XML, relationship targets,
// author text or scoped-down slide contents leave the provider.
export function reviewPresentation(context: Context, query:ReviewContext):ReviewResult {
  const {draft,version,rules,canvas}=context;
  const {target,stage,signal,object}=query;
  const deck=draft.ast.presentation;
  const whole='pptx:presentation';
  const owners=scope(deck,object,context.hidden);
  const checked:string[]=[], unchecked:string[]=[], issues:CompatibilityIssue[]=[];
  const decisions:TargetDecision[]=[...query.decisions];
  const fonts = new Set<string>();
  const generation=localFontGeneration();
  const options=slideRenderOptions(target,rules);
  const source={ast:draft.ast,entries:draft.sourceEntries,snapshot:version};
  let overflow=false, hasRisk=false;
  function issue(id:string,code:string,effect:CompatibilityIssue['effect']) {
    if (issues.length<4096) issues.push({object:id,code,effect});
    else overflow=true;
    if (effect!=='preserve') hasRisk=true;
  }
  if(!context.hidden && !object) unchecked.push('restricted-pages');
  if(stage==='save' && !context.writable) issue(whole,'modification-restricted','blocked');
  if(stage==='calculate') unchecked.push('embedded-calculation');
  if(draft.ast.presentation.package.specialParts.signatures.length) issue(whole,'signed-original','preserve');
  if(draft.ast.identityConflicts?.length) issue(whole,'ambiguous-drawing-identity',stage==='save'?'blocked':'unknown');
  if(!owners.length && !object) checked.push(whole);
  if(!canvas && (stage==='display' || stage==='print')) unchecked.push('device-measurement');
  let page:PresentationSlide|undefined, raster:ReturnType<typeof renderPage>|undefined;
  const measured=canvas && (stage==='display' || stage==='print' || !!object && !!target);
  let fitPolicy:string|undefined;
  for(const {id,shape,slide} of owners) {
    signal?.throwIfAborted();
    if(checked.length>=4096) {overflow=true;break}
    checked.push(id);
    if(!shape) continue;
    if(shape.placeholderSources?.ambiguous) issue(id,'ambiguous-placeholder','unknown');
    if(shape.type==='chart' && !context.restricted && chartSourceOwners(deck,shape).length>1)
      issue(id,'shared-embedded-workbook','preserve');
    if(shape.type==='embedded-object' || shape.type==='video' || shape.type==='audio' || shape.externalSource)
      issue(id,'external-or-device-dependent-playback','unknown');
    if(shape.type==='diagram' || containsMath(shape)) {
      const kind=shape.type==='diagram'?'diagram':'math';
      issue(id,kind+'-native-save','preserve');
      for (const stage of ['display','editing','roundtrip']) issue(id,kind+'-recipient-'+stage,'unknown');
    }
    if(!measured || !shape.textBody) continue;
    if(page!==slide) {
      page=slide;
      try { raster=renderPage(source,slide,{width:640,...options},signal) }
      catch { signal?.throwIfAborted(); raster=undefined }
    }
    const boxes=raster?.boxes.filter(b=>!b.cellId && !b.inherited && b.shapeId===shape.id);
    if(boxes?.length!==1) { issue(id,'unmeasured-text','unknown'); continue }
    const box=itemAt(boxes, 0);
    for(const font of box.fonts) fonts.add(JSON.stringify([font.family,font.variant,font.digest,font.face]));
    if(!box.measured || box.fonts.some(f=>f.fallback || !f.digest)) issue(id,'substitute-or-unavailable-face','unknown');
    if(target && target.fonts!=='device' && target.fonts!=='local' && box.fonts.some(f=>f.family!==target.fonts))
      issue(id,'target-font-mismatch','unknown');
    if(box.overflow.x || box.overflow.y || box.clippedRanges.length) issue(id,'text-outside-frame','unknown');
    if(object===id) {
      const from=shape.placeholderSources?.autofit ?? (shape.textBody.properties?.overflow?'direct':'default');
      decisions.push({rule:'fit-declaration',basis:'document',behavior:from+'/'+box.fit},
        {rule:'measured-fit',basis:'local',behavior:box.fitMethod+'/'+Math.round(box.scale*100000)+'/'+Math.round(box.lineSpaceReduction*1000)});
      fitPolicy=box.fitMethod;
    }
  }
  if(overflow) unchecked.push('truncated-review');
  if(fitPolicy) {
    const index=decisions.findIndex(rule=>rule.rule==='normal-autofit');
    if(index>=0 && itemAt(decisions, index).behavior!==fitPolicy)
      decisions[index]={rule:'normal-autofit',basis:fitPolicy==='measure-and-reflow'?'standard':'document',behavior:fitPolicy};
  }
  const digest=createHash('sha256').update(JSON.stringify([...fonts.keys()].sort())).digest('hex');
  const environment=[canvas?'canvas':'structure','generation='+generation,'faces='+digest].join('/');
  return {local:issues.some(i=>i.effect==='blocked')?'blocked':overflow?'unknown':'allowed',
    recipient:target && hasRisk?'risk':'unknown', checked,unchecked,issues,environment,decisions};
}

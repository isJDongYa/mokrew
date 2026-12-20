import { createHash } from 'node:crypto';
import type { CompatibilityIssue, TargetDecision } from '@mokrew/contracts/document-engine';
import type { ReviewContext, ReviewResult } from '@mokrew/document/native';
import { applyPptxTransaction } from './editor/transaction.js';
import { planFixedText, verifyFixedText } from './editor/fixedTextCopy.js';
import { localFontGeneration, localFont } from './render/localFonts.js';
import { slideRenderOptions, type SlideRules } from './render/fitPolicy.js';
import { measurePageText } from './render/pageInspection.js';
import { renderPage } from './render/pageRaster.js';
import { chartSourceOwners } from './ast/chartSharing.js';

type Node = Readonly<Record<string, any>>;
type Draft = {ast: Node; sourceEntries: ReadonlyMap<string,Uint8Array>; revision:number};
type Owner = {slide:Node; shape?:Node; id:string};
type Context = {
  draft:Draft; version:string; rules?: SlideRules; canvas:boolean;
  protectedCopy:boolean; restricted:boolean; hidden:boolean; writable:boolean;
  current():boolean; compile(draft:Draft):Uint8Array;
};

function scope(deck:Node, object:string|undefined, hidden:boolean) {
  const owners:Owner[]=[];
  let matched=0;
  for(const slide of deck.slides) {
    if(!hidden && slide.hidden) continue;
    const page='pptx:slide:'+slide.id;
    const selected=page===object;
    if(selected) matched++;
    if(!object || selected) owners.push({id:page,slide});
    function visit(shape:Node, inside:boolean) {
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

function containsMath(shape:Node) {
  const math=(body?:Node)=>body?.paragraphs?.some((p:Node)=>p.runs?.some((run:Node)=>run.math));
  return math(shape.textBody) || shape.rows?.some((row:Node)=>row.cells?.some((cell:Node)=>math(cell.textBody)));
}

// A read-only view of the current root. No source XML, relationship targets,
// author text or scoped-down slide contents leave the provider.
export function reviewPresentation(context: Context, query:ReviewContext):ReviewResult {
  const {draft,version,rules,current,compile,canvas}=context;
  const {target,stage,signal,object}=query;
  const deck=draft.ast.presentation;
  const whole='pptx:presentation';
  const selected=scope(deck,object,context.hidden);
  // Conversion is scoped to the requested frame. Every part of the published
  // presentation remains subject to the structural and access checks.
  const owners=stage==='copy' && object ? scope(deck,undefined,context.hidden) : selected;
  const checked:string[]=[], unchecked:string[]=[], issues:CompatibilityIssue[]=[];
  const decisions:TargetDecision[]=[...query.decisions];
  const fonts = new Map<string,Node>();
  const generation=localFontGeneration();
  const writing=stage==='save' || stage==='copy';
  const options=slideRenderOptions(target,rules);
  const source={ast:draft.ast,entries:draft.sourceEntries,snapshot:version};
  let overflow=false, hasRisk=false;
  function issue(id:string,code:string,effect:CompatibilityIssue['effect']) {
    if (issues.length<4096) issues.push({object:id,code,effect});
    else overflow=true;
    if (effect!=='preserve') hasRisk=true;
  }
  if(!context.hidden && !object) unchecked.push('restricted-pages');
  if(writing && !context.writable) issue(whole,'modification-restricted','blocked');
  if(stage==='copy' && (context.protectedCopy || context.restricted)) issue(whole,'copy-restricted','blocked');
  if(stage==='calculate') unchecked.push('embedded-calculation');
  if(draft.ast.presentation.package.specialParts.signatures.length) issue(whole,'signed-original','preserve');
  if(draft.ast.identityConflicts?.length) issue(whole,'ambiguous-drawing-identity',writing?'blocked':'unknown');
  if(!owners.length && !object) checked.push(whole);
  if(!canvas && (stage==='display' || stage==='print' || stage==='copy')) unchecked.push('device-measurement');
  let page:Node|undefined, raster:ReturnType<typeof renderPage>|undefined;
  const measured=canvas && (stage==='display' || stage==='print' || stage==='copy' || !!object && !!target);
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
    if(!measured || !shape.textBody || stage==='copy' && id!==object) continue;
    if(page!==slide) {
      page=slide;
      try { raster=renderPage(source,slide,{width:640,...options},signal) }
      catch { signal?.throwIfAborted(); raster=undefined }
    }
    const boxes=raster?.boxes.filter(b=>!b.cellId && !b.inherited && b.shapeId===shape.id);
    if(boxes?.length!==1) { issue(id,'unmeasured-text','unknown'); continue }
    const box=boxes[0]!;
    for(const font of box.fonts) fonts.set(JSON.stringify([font.family,font.variant,font.digest,font.face]),font);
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
    if(index>=0 && decisions[index]!.behavior!==fitPolicy)
      decisions[index]={rule:'normal-autofit',basis:fitPolicy==='measure-and-reflow'?'standard':'document',behavior:fitPolicy};
  }
  const digest=createHash('sha256').update(JSON.stringify([...fonts.keys()].sort())).digest('hex');
  const environment=[canvas?'canvas':'structure','generation='+generation,'faces='+digest].join('/');
  let copy:ReviewResult['copy'];
  if(stage==='copy' && !issues.some(i=>i.effect==='blocked') && !unchecked.length) {
    const owner=selected.find(o=>o.id===object);
    if(!owner?.shape?.textBody || selected.length!==1) issue(object??whole,'select-one-text-shape','blocked');
    else {
      const plan=planFixedText(draft,version,measurePageText,false,signal,{slideId:owner.slide.id,shapeId:owner.shape.id});
      if(plan.blockers.length || plan.changes.length!==1) issue(owner.id,'cannot-fix-text-losslessly','blocked');
      else {
        const change=plan.changes[0]!;
        issue(owner.id,'automatic-fitting-removed','loss');
        copy={
          changes:['fixed-text/'+owner.id+'/'+Math.round(change.scale*100000)],
          valid:()=>current() && localFontGeneration()===generation && [...fonts.values()].every(f=>{
            if(f.source!=='system') return true;
            const now=localFont(f.family,f.variant);
            return !!now && f.digest===now.digest && f.face===now.face;
          }),
          compile(signal) {
            signal?.throwIfAborted();
            const candidate=applyPptxTransaction(draft,{kind:'document.batch',commands:plan.commands},{signal},draft.revision);
            verifyFixedText(candidate,plan.changes,version,measurePageText,signal);
            signal?.throwIfAborted();
            return compile({...candidate,revision:draft.revision});
          },
        };
      }
    }
  }
  return {local:issues.some(i=>i.effect==='blocked')?'blocked':overflow?'unknown':'allowed',
    recipient:target && hasRisk?'risk':'unknown', checked,unchecked,issues,environment,decisions,copy};
}

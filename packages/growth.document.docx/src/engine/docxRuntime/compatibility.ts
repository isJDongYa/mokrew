import type { CompatibilityIssue, TargetDecision } from '@mokrew/contracts/document-engine';
import type { CompatibilityAdapter, ReviewContext, ReviewResult } from '@mokrew/document/native';
import { docxLayoutProfiles, docxLayoutTarget, docxLineRules, docxOrphanLines } from '@mokrew/document/docx/reflow';
import { sha256Hex } from '@mokrew/document/metadata/sha256';
import type { DocxReadAst } from './ast/agentView.js';
import { docxReadAccess,denyDocxRead } from './ast/access.js';
import { assertDocxProjection } from './ast/projectionBinding.js';
import { docxReferenceProblems } from './ast/nativeReferences.js';
import { findParagraphLocation } from './ast/documentTree.js';
import { latestDocxLayout } from './ast/layout.js';
import { layoutConversion } from './editor/layoutCopy.js';

type Ast = DocxReadAst & {
  container: { signatureInspection:{ signatures:readonly unknown[] } };
  word: { compatibility?: {alternateContent?: readonly { selected:number|'fallback'|null }[]; unrecognizedMarkup?:readonly unknown[] } };
};
type Session = {
  ast():Ast;
  encrypted():boolean;
  planLayoutConversion():ReviewResult['copy'];
};
type Findings = (code:string,object:string,effect:CompatibilityIssue['effect'])=>void;
const digest = (value:unknown)=>sha256Hex(Buffer.from(JSON.stringify(value)));
const root='docx:document';

// Compare by owner and relationship. A previously damaged source is allowed
// to retain its precise fault, never to substitute a different damaged target.
function checkReferences(ast:Ast, add:Findings) {
  assertDocxProjection(ast);
  const {container}=ast;
  const missing = new Set(ast.sourceMissingTargets?.map(r=>JSON.stringify([r.part,r.id,r.target])));
  for (const {part,id,target} of container.missingTargets??[]) {
    const retained=missing.has(JSON.stringify([part,id,target]));
    add(retained?'missing-source-target':'new-missing-target',part+'#'+id,retained?'preserve':'blocked');
  }
  const key = (p:NonNullable<Ast['sourceReferenceProblems']>[number]) =>
    JSON.stringify([p.part,p.kind,p.id,p.owner,p.retainedDigest]);
  const baseline = new Map(ast.sourceReferenceProblems?.map(p=>[key(p),p.count]));
  for (const issue of docxReferenceProblems(ast.xmlParts,container.relationshipSets,container.parts)) {
    const retained = (baseline.get(key(issue))??0)>=issue.count;
    add((retained?'retained-':'introduced-')+issue.kind,issue.part+'#'+issue.owner,retained?'preserve':'blocked');
  }
  if (container.signatureInspection.signatures.length)
    add('signed-package',root,ast.xmlParts.some(part=>part.modified)?'blocked':'preserve');
}

function paragraphPolicy(ast:Ast, request:ReviewContext, decisions:TargetDecision[], add:Findings) {
  const {object,target}=request;
  const {word}=ast;
  const profile=target ? docxLayoutTarget(target) : docxLayoutProfiles.standard;
  const settings=word.settings;
  const mode=settings?.compatibilityMode;
  decisions.push({rule:'compatibility-mode',behavior:mode && /^\d{1,3}$/u.test(mode)?mode:'standard',
    basis:mode?'document':'standard'});
  if (target && profile===docxLayoutProfiles.standard)
    decisions.push({rule:'profile',behavior:'standard-no-matching-exception',basis:'standard'});
  if (!object || object===root) return;
  const paragraph = findParagraphLocation(word.blocks,object)?.paragraph;
  if (!paragraph) {
    if (!word.blocks.some(block=>block.id===object) && !word.sections.some(section=>section.id===object)
        && !ast.source.parts.some(part=>part.path===object))
      add('object-unavailable',object,'unknown');
    return;
  }
  const style=paragraph.paragraphFormat??{};
  const rules=docxLineRules(style,settings?.legacyCompatibility??{},paragraph.text,profile);
  if (rules.source==='wordWrap' || rules.source==='lineWrapLikeWord6') {
    decisions.push({rule:'implicit-digits',basis:'document',behavior:rules.source+'='+
      (rules.source==='wordWrap'?style.wordWrap:settings?.legacyCompatibility?.lineWrapLikeWord6)});
  }
  decisions.push({rule:'break-source',behavior:rules.source,basis:rules.source==='standard'?'standard':
    rules.source==='consecutive-digits'?'observed':'document',
    ...(rules.source==='consecutive-digits'?{evidence:'DOCX-07-ST-05/06'}:{})},
    {rule:'orphan-lines',behavior:String(docxOrphanLines(style,profile)),
      basis:typeof style.widowControl==='boolean'?'document':'standard'});
}

function reviewDocx(session:Session,request:ReviewContext):ReviewResult {
  const {object,stage,target,viewId,signal}=request;
  const access=docxReadAccess(request.access);
  if(access && (!access.scopes.includes('body') || stage==='copy'))denyDocxRead();
  const ast=session.ast();
  const {word,container}=ast;
  const issues:CompatibilityIssue[]=[];
  const checked=['source-profile','settings'];
  const unchecked:string[]=[];
  const decisions=[...request.decisions];
  let bounded=false;
  const add:Findings=(code,id,effect)=>{
    signal?.throwIfAborted();
    if (issues.length>=4095) {
      if (!bounded) unchecked.push('remaining-objects');
      bounded=true;
      if (effect==='blocked' && issues.length===4095) issues.push({code:'unsafe-output',object:root,effect});
      return;
    }
    issues.push({code,object:id.length>512?'object:'+digest(id):id,effect});
  };
  if(access) {
    assertDocxProjection(ast);
    if(object && object!==root && !findParagraphLocation(word.blocks,object) &&
      !word.blocks.some(block=>block.id===object) && !word.sections.some(section=>section.id===object))denyDocxRead();
    unchecked.push('outside-authorized-body');
  } else {
    checked.push('native-references','signature-coverage');
    checkReferences(ast,add);
  }
  paragraphPolicy(ast,request,decisions,add);
  const localScope=!!object && object!==root;
  const copy=stage==='copy';
  const pageReview=stage==='display'||stage==='print'||stage==='calculate';
  const layout=pageReview ? latestDocxLayout(ast,viewId,stage==='print'?'print':'display') : undefined;
  const environment=digest([ast.source.standard.profile,word.settings?.compatibilityMode,
    word.settings?.legacyCompatibility,word.sections.map(section=>section.pageLayout),layout?.fingerprint]);
  if (localScope) unchecked.push('outside-requested-object');
  if (pageReview) {
    const profile=target?docxLayoutTarget(target):docxLayoutProfiles.standard;
    checked.push('layout-environment');
    if (!layout || layout.purpose!==(stage==='print'?'print':'display') || layout.profile!==profile.id) {
      unchecked.push('matching-pagination');
    } else {
      checked.push('layout:'+layout.fingerprint,'laid-out-pages:'+layout.pages.length);
      if (!layout.complete) unchecked.push('pending-pagination');
      if (layout.missingFonts) {
        add('substituted-or-missing-font',object??root,'unknown');
        unchecked.push('exact-page-numbers');
      }
      const sheet=layout.pages[0];
      if (sheet?.width && sheet.height) {
        checked.push('paper-css-px:'+sheet.width+'x'+sheet.height);
        decisions.push({rule:'paper-source',basis:layout.paperOverride?'local':'document',
          behavior:layout.paperOverride?'print-override':'document-section'});
      }
      if(layout.viewId)checked.push('view:'+layout.viewId.slice(0,507));
      if(layout.glyphs?.length)for(const glyph of layout.glyphs.slice(0,32))
        checked.push('font:'+glyph.start+'-'+glyph.end+':'+glyph.source+':'+glyph.family.slice(0,255));
      if (!layout.glyphs?.length) unchecked.push('font-selection');
      else checked.push('selected-glyph-metrics');
    }
  }

  // Copy changes a single declaration on a private root. Ordinary save and
  // rendering always keep all branches and authored compatibility flags.
  let proposal:ReviewResult['copy'];
  if (copy) {
    checked.push('mode-conversion');
    if (container.signatureInspection.signatures.length || session.encrypted() || word.settings?.documentProtection?.enforcement)
      add('protected-mode-conversion',root,'blocked');
    else if (!layoutConversion(ast)) unchecked.push('unambiguous-legacy-mode');
    else if (!localScope) {
      proposal=session.planLayoutConversion();
      add('compatibility-mode-to-15',word.settings!.partPath!,'change');
    }
  } else if(!access) {
    checked.push('alternate-content','opaque-parts','retained-imports','external-addresses','table-conditions');
    // Only the observed build has a demonstrated loss of authored band
    // switches on re-save. Preserve all source declarations in normal output.
    const resave=stage==='save' && target && docxLayoutTarget(target)===docxLayoutProfiles.desktop;
    for (const block of word.blocks) {
      if (block.type!=='table' || !('lookDeclaration' in block) || localScope && object!==block.id) continue;
      const table=block as {id:string;lookDeclaration?:{switches:Record<string,{conflict:boolean}>};
        rows:readonly {cells:readonly {styleTrace?:{shadingSource:string}}[]}[]};
      if (!table.lookDeclaration) continue;
      if (Object.values(table.lookDeclaration.switches).some(flag=>flag.conflict))
        add('table-look-named-over-mask',table.id,'preserve');
      if (resave && table.rows.some(row=>row.cells.some(cell=>/^band[12]Horz$/u.test(cell.styleTrace?.shadingSource??'')))) {
        add('recipient-band-switch-loss-on-resave',table.id,'loss');
        if (!decisions.some(d=>d.rule==='row-banding-resave')) decisions.push({
          rule:'row-banding-resave',behavior:'keep-authored-switches-warn-resave',basis:'observed',
          evidence:'DOCX-07-DS-05/D008/07aca519153f/1d599d7a56'});
      }
    }
    for (const [i,branch] of (word.compatibility?.alternateContent??[]).entries()) {
      const id=container.documentPart+'#alternate-'+(i+1);
      add(branch.selected===null?'no-active-representation':'alternate-representations',id,
        branch.selected===null?'unknown':'preserve');
      if (target) {
        add('recipient-branch-selection',id,'unknown');
        add('recipient-reedit-and-resave',id,'unknown');
      }
    }
    for (const part of ast.source.parts) {
      if (part.representation==='opaque-part' && (!localScope || object===part.path)) {
        add('opaque-part',part.path,'preserve');
        if (target) add('recipient-payload-retention',part.path,'unknown');
      }
    }
    if (word.compatibility?.unrecognizedMarkup?.length) add('extension-markup',container.documentPart,'preserve');
    for (const block of word.blocks) {
      if (block.type==='alt-chunk' && block.recovery?.state==='source-retained')
        add('damaged-import-retained',block.id??container.documentPart,'preserve');
    }
    for (const set of container.relationshipSets) for (const link of set.relationships)
      if (link.targetMode==='External') add('external-not-fetched',set.sourcePart+'#'+link.id,'preserve');
  }
  if (target && !copy) unchecked.push('recipient-runtime');
  const blocked=issues.some(issue=>issue.effect==='blocked');
  return {local:blocked?'blocked':access?'unknown':issues.some(issue=>issue.code==='object-unavailable')?'unknown':'allowed',
    recipient:target && issues.some(issue=>issue.effect==='unknown'||issue.effect==='loss')?'risk':'unknown',
    checked,unchecked,issues,environment,decisions,copy:proposal};
}

export const docxCompatibility:CompatibilityAdapter={
  version:'docx-2',
  targets:[
    {product:'desktop-word',version:docxLayoutProfiles.desktop.version,platform:'macos',language:'zh-CN',fonts:'device',purpose:'display'},
    {product:'microsoft-word',version:'16.118.26121439',platform:'macos',language:'zh-CN',fonts:'device',purpose:'display'},
  ],
  review(native,request){ return reviewDocx(native as unknown as Session,request) },
  checkSave(native) {
    checkReferences((native as unknown as Session).ast(),(code,object,effect)=>{
      if (effect==='blocked') throw Object.assign(new Error('Word 输出存在未解决的依赖 '+object),{code,object});
    });
  },
};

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
import type { CompatibilityIssue, TargetDecision } from '@mokrew/contracts/document-engine';
import type { CompatibilityAdapter, NativeSession, ReviewContext, ReviewResult } from '@mokrew/document/native';
import { docxLayoutProfiles, docxLayoutTarget, docxReviewTargets, docxLineRules, docxOrphanLines } from '@mokrew/docx-shared/reflow';
import { sha256Hex } from '@mokrew/document/metadata/sha256';
import type { DocxReadAst } from './ast/agentView.js';
import { docxReadAccess,denyDocxRead } from './ast/access.js';
import { assertDocxProjection } from './ast/projectionBinding.js';
import { docxReferenceProblems } from './ast/nativeReferences.js';
import { findParagraphLocation } from './ast/documentTree.js';
import { breakDecision, bandResaveDecision } from './compatibility/profile.js';
import { latestDocxLayout } from './ast/layout.js';

type Ast = DocxReadAst;
type Session = Omit<NativeSession<Ast>, 'ast'> & {
  ast():Ast;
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

function paragraphPolicy(ast:Ast, request:ReviewContext, profile:ReturnType<typeof docxLayoutTarget>,
    decisions:TargetDecision[], add:Findings) {
  const {object,target}=request;
  const {word}=ast;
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
  decisions.push(breakDecision(rules.source),
    {rule:'orphan-lines',behavior:String(docxOrphanLines(style,profile)),
      basis:typeof style.widowControl==='boolean'?'document':'standard'});
}

function reviewDocx(session:Session,request:ReviewContext):ReviewResult {
  const {object,stage,target,viewId,signal}=request;
  const access=docxReadAccess(request.access);
  if(access && !access.scopes.includes('body'))denyDocxRead();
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
  const profile=target ? docxLayoutTarget(target) : docxLayoutProfiles.standard;
  paragraphPolicy(ast,request,profile,decisions,add);
  const localScope=!!object && object!==root;
  const pageReview=stage==='display'||stage==='print'||stage==='calculate';
  const layout=pageReview ? latestDocxLayout(ast,viewId,stage==='print'?'print':'display') : undefined;
  const environment=digest([ast.source.standard.profile,word.settings?.compatibilityMode,
    word.settings?.legacyCompatibility,word.sections.map(section=>section.pageLayout),layout?.fingerprint]);
  if (localScope) unchecked.push('outside-requested-object');
  if (pageReview) {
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

  if (!access) {
    checked.push('alternate-content','opaque-parts','retained-imports','external-addresses','table-conditions');
    const bandRisk = bandResaveDecision(stage, profile);
    for (const block of word.blocks) {
      if (block.type!=='table' || !('lookDeclaration' in block) || localScope && object!==block.id) continue;
      const table=block;
      if (!table.lookDeclaration) continue;
      if (Object.values(table.lookDeclaration.switches).some(flag=>flag.conflict))
        add('table-look-named-over-mask',table.id,'preserve');
      if (bandRisk && table.rows.some(row=>row.cells.some(cell=>/^band[12]Horz$/u.test(cell.styleTrace?.shadingSource??'')))) {
        add('recipient-band-switch-loss-on-resave',table.id,'loss');
        if (!decisions.some(d=>d.rule===bandRisk.rule)) decisions.push(bandRisk);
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
  if (target) unchecked.push('recipient-runtime');
  const blocked=issues.some(issue=>issue.effect==='blocked');
  return {local:blocked?'blocked':access?'unknown':issues.some(issue=>issue.code==='object-unavailable')?'unknown':'allowed',
    recipient:target && issues.some(issue=>issue.effect==='unknown'||issue.effect==='loss')?'risk':'unknown',
    checked,unchecked,issues,environment,decisions};
}

export const docxCompatibility={
  version:'docx-3',
  targets:docxReviewTargets,
  review(native: Session,request: ReviewContext){ return reviewDocx(native,request) },
  checkSave(native: Session) {
    checkReferences(native.ast(),(code,object,effect)=>{
      if (effect==='blocked') throw Object.assign(new Error('Word 输出存在未解决的依赖 '+object),{code,object});
    });
  },
} satisfies CompatibilityAdapter;

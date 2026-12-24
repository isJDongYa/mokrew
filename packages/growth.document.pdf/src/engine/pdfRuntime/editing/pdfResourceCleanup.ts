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
import { optionalField, isList } from '@mokrew/contracts/field-values';
import { decodePdfStreamDataWithDiagnostics } from '../filters/pdfFilters.js';
import { parsePdfContentStreamAst } from '../content/pdfContentStream.js';
import { applyPdfDocumentAstMutation, compilePdfDocumentAst, createPdfDocumentAst, materializePdfDocumentAst,
  parsePdfDocumentAst } from '../document/pdfDocumentAst.js';
import { pdfNameValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { type PdfValue, isPdfDict,isPdfRef,isPdfStream,objectKey } from '@mokrew/document/pdf/syntax/pdfValues';
import { countPdfSignatures } from './pdfSignatureEditingPolicy.js';
import type { PdfDocumentModel } from '../document/pdfDocumentModel.js';

const categories=['Font','XObject','ExtGState','ColorSpace','Pattern','Shading','Properties'] as const;
const operators:Readonly<Record<string,Category>>={
  Tf:'Font',Do:'XObject',gs:'ExtGState',CS:'ColorSpace',cs:'ColorSpace',
  SCN:'Pattern',scn:'Pattern',sh:'Shading',DP:'Properties',BDC:'Properties',
} as const;
const devices=new Set(['DeviceGray','DeviceRGB','DeviceCMYK','Pattern','G','RGB','CMYK']);
const defaults=['DefaultGray','DefaultRGB','DefaultCMYK'];
type Category=typeof categories[number];
type Dictionary=import('@mokrew/document/pdf/syntax/pdfValues').PdfDictValue;
type Stream=import('@mokrew/document/pdf/syntax/pdfValues').PdfStreamValue;
type Scope={
  resources:Dictionary;
  owners:Set<string>;
  pages:Set<number>;
  used:Map<Category,Set<string>>;
  incomplete:boolean;
};
type Removal={category:Category;name:string;pages:number[];reference?:string};
type Scan={page:number;streams:Map<Scope,Set<Stream>>;colors:Map<Scope,Set<PdfValue | undefined>>};
type Usage={removals:Removal[]; skipped:number; scopes:number; replacements:Map<Dictionary,Dictionary>};

const asRef=(value:PdfValue | undefined)=>isPdfRef(value) ? objectKey(value.objectNumber,value.generationNumber) : undefined;

function requireWritable(model:PdfDocumentModel) {
  if (model.security.encrypted || countPdfSignatures(model)) throw new Error('请打开未签名、未加密的 PDF 以清理未使用的资源。');
  if (model.getPageTree().repairs.length || model.xref.repairs?.length) throw new Error('请先修复 PDF 的页面树和交叉引用。');
}

function scanResources(model:PdfDocumentModel,signal?:AbortSignal): Usage {
  signal?.throwIfAborted();
  requireWritable(model);
  const scopes=new Map<Dictionary,Scope>();
  const references=new Map<object,string>();
  let operations=0;
  let decodedBytes=0;
  for (const [ref,{value}] of model.objects) {
    if (value && typeof value==='object') references.set(value,ref);
  }
  const resolve=(value:PdfValue | undefined)=>model.resolve(value);
  const dict=(value:PdfValue | undefined)=>{
    const resolved=resolve(value);
    return isPdfDict(resolved) ? resolved : undefined;
  };
  function step() {
    if (operations % 1024===0) signal?.throwIfAborted();
    if (++operations>1_000_000) throw new RangeError('PDF 资源检查超出操作数限制。');
  }
  function visit(resources:Dictionary,page:number,owner?:string) {
    let scope=scopes.get(resources);
    if (!scope) {
      scope={resources,owners:new Set<string>(),pages:new Set<number>(),used:new Map<Category, Set<string>>(),incomplete:false};
      scopes.set(resources,scope);
    }
    if (owner) scope.owners.add(owner);
    scope.pages.add(page);
    return scope;
  }

  function nested(raw:PdfValue | undefined,scope:Scope,scan:Scan,owner?:string):Scope | undefined {
    if (raw===undefined) return scope;
    const resources=dict(raw);
    if (resources) return visit(resources,scan.page,owner);
    scope.incomplete=true;
    return undefined;
  }

  function touch(scope:Scope,category:Category,name:string,scan:Scan,depth:number) {
    if (depth>40) { scope.incomplete=true; return }
    const entries=dict(scope.resources.entries[category])?.entries;
    if (!entries || !Object.hasOwn(entries,name)) { scope.incomplete=true; return }
    const visited=scope.used.get(category) ?? new Set<string>();
    visited.add(name);
    scope.used.set(category,visited);
    const value=resolve(entries[name]);
    const key=value && typeof value==='object' ? references.get(value) : undefined;
    if (category==='XObject') {
      const type=isPdfStream(value) ? pdfNameValue(value.dict.entries.Subtype) : null;
      if (type==='Form') form(value,scope,scan,depth+1);
      else if (type==='Image') image(value,scope,scan,depth+1);
      else scope.incomplete=true;
    } else if (category==='Font') {
      const font=dict(value);
      if (pdfNameValue(font?.entries.Subtype)!=='Type3') return;
      const child=nested(font?.entries.Resources,scope,scan,key);
      const glyphs=dict(font?.entries.CharProcs);
      if (child && glyphs) {
        keepDefaults(child,scan);
        for (const stream of Object.values(glyphs.entries)) program([stream],child,scan,depth+1);
      }
      else if (child) child.incomplete=true;
    } else if (category==='ExtGState') {
      graphicsState(value,scope,scan,depth+1);
    } else if (category==='ColorSpace') {
      color(value,scope,scan,depth+1);
    } else if (category==='Pattern') {
      const entries=(isPdfStream(value) ? value.dict : dict(value))?.entries;
      if (entries?.PatternType===1) form(value,scope,scan,depth+1);
      else if (entries?.PatternType===2) {
        shading(entries.Shading,scope,scan,depth+1);
        if (entries.ExtGState!==undefined) graphicsState(entries.ExtGState,scope,scan,depth+1);
      } else scope.incomplete=true;
    } else if (category==='Shading') {
      shading(value,scope,scan,depth+1);
    }
  }
  function color(raw:PdfValue | undefined,scope:Scope,scan:Scan,depth:number) {
    if (depth>40) { scope.incomplete=true; return }
    const value=resolve(raw);
    const visited=scan.colors.get(scope) ?? new Set<PdfValue | undefined>();
    if (visited.has(value)) return;
    visited.add(value);
    scan.colors.set(scope,visited);
    const name=pdfNameValue(value);
    if (name) {
      if (!devices.has(name)) touch(scope,'ColorSpace',name,scan,depth+1);
      return;
    }
    if (!isList(value)) { scope.incomplete=true; return }
    const family=pdfNameValue(resolve(value[0]));
    if (family==='Indexed' || family==='I' || family==='Pattern') {
      if (value.length>1) color(value[1],scope,scan,depth+1);
    } else if (family==='Separation' || family==='DeviceN') {
      color(value[2],scope,scan,depth+1);
    } else if (family==='ICCBased') {
      const profile=resolve(value[1]);
      if (!isPdfStream(profile)) { scope.incomplete=true; return }
      const alternative=profile.dict.entries.Alternate;
      if (alternative!==undefined) color(alternative,scope,scan,depth+1);
    } else if (family!=='CalGray' && family!=='CalRGB' && family!=='Lab') {
      scope.incomplete=true;
    }
  }
  function image(raw:PdfValue | undefined,scope:Scope,scan:Scan,depth:number) {
    if (depth>40 || !isPdfStream(raw)) { scope.incomplete=true; return }
    const {ColorSpace,SMask,Mask}=raw.dict.entries;
    if (ColorSpace!==undefined) color(ColorSpace,scope,scan,depth+1);
    for (const value of [resolve(SMask),resolve(Mask)]) {
      if (isPdfStream(value)) image(value,scope,scan,depth+1);
    }
  }
  function shading(raw:PdfValue | undefined,scope:Scope,scan:Scan,depth:number) {
    const value=resolve(raw);
    const candidate=isPdfStream(value) ? value.dict : dict(value);
    if (!candidate) { scope.incomplete=true; return }
    color(candidate.entries.ColorSpace,scope,scan,depth+1);
  }
  function graphicsState(raw:PdfValue | undefined,scope:Scope,scan:Scan,depth:number) {
    const entries=dict(raw)?.entries;
    if (!entries) { scope.incomplete=true; return }
    const font=resolve(entries.Font);
    if (isList(font)) {
      const name=pdfNameValue(resolve(font[0]));
      if (name) touch(scope,'Font',name,scan,depth+1);
      else {
        const glyphFont=dict(font[0]);
        if (pdfNameValue(glyphFont?.entries.Subtype)==='Type3') scope.incomplete=true;
      }
    }
    const mask=dict(entries.SMask);
    if (mask) form(mask.entries.G,scope,scan,depth+1);
  }
  function form(raw:PdfValue | undefined,scope:Scope,scan:Scan,depth:number) {
    if (depth>40) { scope.incomplete=true; return }
    const stream=resolve(raw);
    if (!isPdfStream(stream)) { scope.incomplete=true; return }
    const child=nested(stream.dict.entries.Resources,scope,scan,references.get(stream));
    if (child) {
      keepDefaults(child,scan);
      program([stream],child,scan,depth+1);
    }
  }
  function keepDefaults(scope:Scope,scan:Scan) {
    const spaces=dict(scope.resources.entries.ColorSpace)?.entries;
    for (const name of defaults) if (spaces && Object.hasOwn(spaces,name)) touch(scope,'ColorSpace',name,scan,0);
  }
  function commands(data:string,scope:Scope,scan:Scan,depth:number) {
    const ast=parsePdfContentStreamAst(data);
    if (ast.trailingOperandCount || ast.compatibilityDepth) scope.incomplete=true;
    for (const node of ast.nodes) {
      step();
      if (node.operandError || !node.supported || node.ignoredInCompatibility) {
        scope.incomplete=true;
        continue;
      }
      const operator=node.operator;
      if (node.operator==='BI' && 'inlineImage' in node) {
        const colorSpace=node.inlineImage?.dict.entries.ColorSpace;
        if (colorSpace!==undefined) color(colorSpace,scope,scan,depth+1);
      }
      if (!Object.hasOwn(operators,operator)) continue;
      const category=operators[operator];
      if (!category) continue;
      const x=category==='Properties' ? node.operands[1] : category==='Pattern' ? node.operands.at(-1) : node.operands[0];
      if (category==='ColorSpace') { color(x,scope,scan,depth+1); continue }
      const name=pdfNameValue(x);
      if (name) touch(scope,category,name,scan,depth+1);
    }
  }
  function program(bits:(PdfValue | undefined)[],scope:Scope,scan:Scan,depth:number) {
    if (depth>40) { scope.incomplete=true; return }
    const streams=scan.streams.get(scope) ?? new Set<Stream>();
    scan.streams.set(scope,streams);
    const text:string[]=[];
    for (const raw of bits) {
      const value=resolve(raw);
      if (!isPdfStream(value)) { scope.incomplete=true; continue }
      const stream=value;
      if (bits.length===1 && streams.has(stream)) continue;
      streams.add(stream);
      if (stream.dict.entries.F!==undefined) { scope.incomplete=true; continue }
      let decoded: ReturnType<typeof decodePdfStreamDataWithDiagnostics>;
      try { decoded=decodePdfStreamDataWithDiagnostics(stream.data,stream.dict,{limits:{maxDecodedBytes:8*1024*1024}}) }
      catch { scope.incomplete=true; continue }
      if (decoded.unsupportedFilters.length) { scope.incomplete=true; continue }
      decodedBytes+=decoded.data.length;
      if (decodedBytes>64*1024*1024) throw new RangeError('PDF 资源检查超出内容流大小限制。');
      text.push(decoded.data.toString('latin1'));
    }
    if (!text.length) return;
    try { commands(text.join('\n'),scope,scan,depth) }
    catch (error) {
      if (error instanceof RangeError || signal?.aborted) throw error;
      scope.incomplete=true;
    }
  }
  function annotations(raw:PdfValue | undefined,scope:Scope,scan:Scan) {
    const values=resolve(raw);
    if (!isList(values)) { if (raw!==undefined) scope.incomplete=true; return }
    for (const value of values) {
      step();
      const annotation=dict(value);
      if (!annotation) { scope.incomplete=true; continue }
      const appearance=dict(annotation.entries.AP)?.entries;
      if (!appearance && annotation.entries.AP!==undefined) scope.incomplete=true;
      for (const raw of Object.values(appearance ?? {})) {
        const candidate=resolve(raw);
        if (isPdfStream(candidate)) form(candidate,scope,scan,0);
        else if (isPdfDict(candidate)) for (const branch of Object.values(candidate.entries)) form(branch,scope,scan,0);
        else scope.incomplete=true;
      }
      const decorations=dict(annotation.entries.MK)?.entries;
      for (const key of ['I','RI','IX']) if (decorations?.[key]!==undefined) form(decorations[key],scope,scan,0);
      if (pdfNameValue(annotation.entries.Subtype)!=='FreeText' && pdfNameValue(annotation.entries.Subtype)!=='Widget') continue;
      const inherited=new Set<Dictionary>();
      for (let field:Dictionary|undefined=annotation; field && !inherited.has(field); field=dict(field.entries.Parent)) {
        step();
        inherited.add(field);
        const defaults=resolve(field.entries.DA);
        if (typeof defaults==='string') {
          try { commands(defaults,scope,scan,0) }
          catch (error) { if (error instanceof RangeError || signal?.aborted) throw error; scope.incomplete=true; }
          break;
        }
      }
    }
  }

  for (const page of model.getPages()) {
    step();
    const root=visit(page.resources,page.pageNumber,asRef(page.inheritance.attributes.Resources.objectRef));
    const scan:Scan={page:page.pageNumber,streams:new Map<Scope, Set<Stream>>(),colors:new Map<Scope, Set<PdfValue | undefined>>()};
    // Defaults can also be used implicitly by device-color painting and by image samples.
    keepDefaults(root,scan);
    const contents=resolve(page.dict.entries.Contents);
    if (page.dict.entries.Contents!==undefined) program(isList(contents) ? contents : [contents],root,scan,0);
    annotations(page.dict.entries.Annots,root,scan);
  }

  const replacements=new Map<Dictionary,Dictionary>();
  const removals:Removal[]=[];
  let skipped=0;
  for (const scope of scopes.values()) {
    let blocked=scope.incomplete;
    const key=references.get(scope.resources);
    if (key) {
      for (const edge of model.objectReferences.incoming.get(key) ?? []) {
        if (!edge.fromKey || !scope.owners.has(edge.fromKey) || edge.path.at(-1)!=='Resources') blocked=true;
      }
    }
    if (blocked) { skipped++; continue }
    const entries={...scope.resources.entries};
    for (const category of categories) {
      const family=dict(entries[category]);
      if (!family) continue;
      const used=scope.used.get(category);
      const unused=Object.entries(family.entries).filter(([name])=>!used?.has(name));
      if (!unused.length) continue;
      for (const [name,raw] of unused) removals.push({category,name,pages:[...scope.pages],...optionalField('reference', asRef(raw)?.replace(' ',':'))});
      const survivors=Object.entries(family.entries).filter(([name])=>used?.has(name));
      if (survivors.length) entries[category]={kind:'dict',entries:Object.fromEntries(survivors)};
      else delete entries[category];
    }
    if (categories.some(category=>entries[category]!==scope.resources.entries[category])) replacements.set(scope.resources,{kind:'dict',entries});
  }
  return {replacements,removals,skipped,scopes:scopes.size};
}

type CleanupSource = PdfDocumentModel | ReturnType<typeof createPdfDocumentAst>;

function cleanupModel(source:CleanupSource) {
  const ast = 'kind' in source ? source : createPdfDocumentAst(source,{repairPageTree:false});
  return materializePdfDocumentAst(ast);
}

export function inspectPdfResourceCleanup(source:CleanupSource,signal?:AbortSignal) {
  const model=cleanupModel(source);
  const {removals,skipped,scopes}=scanResources(model,signal);
  return {removals,skipped,scopes};
}

export function createPdfResourceCleanupCopy(source:CleanupSource,signal?:AbortSignal) {
  const model=cleanupModel(source);
  const plan=scanResources(model,signal);
  if (!plan.removals.length) throw new Error('当前 PDF 没有可清理的未使用资源。');
  signal?.throwIfAborted();
  // Each direct resource dictionary belongs to a page, pages node, program
  // stream or font. Indirect dictionaries are replaced at their own object.
  const objects: Array<import('@mokrew/document/pdf/syntax/pdfValues').PdfDocumentMutation['objects'][number]>=[];
  for (const {objectNumber,generationNumber,value} of model.objects.values()) {
    signal?.throwIfAborted();
    const owner=isPdfStream(value) ? value.dict : value;
    if (!isPdfDict(owner)) continue;
    const replacement=plan.replacements.get(owner);
    const resources=owner.entries.Resources;
    const nested=isPdfDict(resources) ? plan.replacements.get(resources) : undefined;
    const dict=replacement ?? (nested && {...owner,entries:{...owner.entries,Resources:nested}});
    if (!dict) continue;
    const ref: import('@mokrew/document/pdf/syntax/pdfValues').PdfRefValue={kind:'ref',objectNumber,generationNumber};
    objects.push({ref,value:isPdfStream(value)?{...value,dict}:dict});
  }
  const fork=createPdfDocumentAst(model,{repairPageTree:false});
  const changed=applyPdfDocumentAstMutation(fork,{objects});
  if (changed===fork) throw new Error('未找到需要清理的资源字典。');
  signal?.throwIfAborted();
  const bytes=compilePdfDocumentAst(changed,{mode:'full',preservePageTree:true});
  signal?.throwIfAborted();
  const reopened=parsePdfDocumentAst(bytes,{strictPageTree:true});
  if (reopened.pages.length!==fork.pages.length || reopened.model.objectReferences.unresolved.length ||
      scanResources(reopened.model,signal).removals.length) throw new Error('清理后的 PDF 未通过引用复核，已停止输出。');
  return {base64:bytes.toString('base64'),pages:reopened.pages.length,removed:plan.removals.length,size:bytes.length};
}

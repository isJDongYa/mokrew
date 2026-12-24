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
// Exercise physical field witnesses found by the linked-definition walk.
// Keep the source untouched. Only the adversarial fixture builder bypasses
// the editor so that it can produce deliberately invalid inputs for it.
import {dependencyRules,verifyDependency} from './standard-field-conditions.mjs';
import assert from 'node:assert/strict';
import { engine, sha } from './runtime.mjs';
import { installed } from '../../document-check.mjs';
import {existsSync,mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join,basename} from 'node:path';

const entries=value=>Array.isArray(value) ? value : value?.kind==='stream' ? value.dict.entries
  : value?.kind==='dict' ? value.entries : undefined;
const keyOf=(schema,key)=>JSON.stringify([schema,key]);
const refOf=id=>{const [objectNumber,generationNumber]=id.split(':').map(Number);return {kind:'ref',objectNumber,generationNumber}};
const label=ref=>ref.objectNumber+' '+ref.generationNumber;
function locate(value,frame,depth=0) {
  if (value===frame) return [];
  if (depth>100 || !entries(value)) return;
  for (const [key,child] of Object.entries(entries(value))) {
    const next=locate(child,frame,depth+1);
    if (next) return [Array.isArray(value) ? Number(key) : key,...next];
  }
}
function edit(value,path,modify) {
  if (Array.isArray(value)) {
    const copy=[...value];
    if (path.length) copy[path[0]]=edit(copy[path[0]],path.slice(1),modify);
    else modify(copy);
    return copy;
  }
  const copy={...entries(value)};
  if (path.length) copy[path[0]]=edit(copy[path[0]],path.slice(1),modify);
  else modify(copy);
  return value.kind==='stream' ? {...value,dict:{...value.dict,entries:copy}} : {...value,entries:copy};
}
function canonical(value) {
  if (Buffer.isBuffer(value) || value instanceof Uint8Array) return {size:value.length,sha256:sha(value)};
  if (Array.isArray(value)) return value.map(canonical);
  if (value?.kind==='stream') return {kind:'stream',dict:canonical(value.dict),bytes:canonical(value.data)};
  if (value?.kind==='dict') return {kind:'dict',entries:Object.fromEntries(Object.keys(value.entries).sort().map(k=>[k,canonical(value.entries[k])]))};
  return value;
}
function availability(row,schema) {
  // A developer-extensions entry declares its own applicability. Testing
  // its individual members against itself would mask type and presence errors.
  if(schema==='GTSm_DevExtensions'||schema==='Extensions' && row.key==='GTSm')
    return {minVersion:/,2\.0\)/u.test(row.since)?2:1.7};
  if(row.since==='fn:Extension(AAPL,1.2)') return {minVersion:1.2};
  if (/^\d+\.\d+$/u.test(row.since)) return {minVersion:Number(row.since)};
  const parsed=/^fn:Extension\((\w+),(\d\.\d)\)$/u;
  const fallback=/^fn:Eval\(fn:Extension\((\w+),(\d\.\d)\) \|\| (\d\.\d)\)$/u;
  const match=parsed.exec(row.since) ?? fallback.exec(row.since);
  if (!match) return {};
  const descriptor={
    ADBE_Extn3:{prefix:'ADBE',levels:[3,5,8]},
    ETSI_PAdES:{any:[{prefix:'ESIC',levels:[1,2]},{prefix:'ADBE',levels:[8]}]},
    ISO_21812:{prefix:'GTSm',levels:[1]},
    ISO_19005_3:{profile:'PDF/A-3'},
    PDF_VT2:{profile:'PDF/VT'},
    WTPDF:{profile:'WTPDF'},
    EAPDF_1:{profile:'EA-PDF'},
    ISO_TS_24064:{prefix:'ISO_',levels:[24064]},
    ISO_TS_32007:{prefix:'ISO_',levels:[32007]},
  }[match[1]];
  return descriptor ? {extension:{...descriptor,baseVersion:match[2]},...(match[3] ? {minVersion:Number(match[3])} : {})} : {};
}
function fieldDefault(row,owner,path) {
  let value=row.defaultValue;
  let type=row.type;
  if (value?.includes(';')) {
    const choices=value.split(';');
    const declared=type.split(';');
    assert.equal(choices.length,declared.length);
    const nonempty=choices.map((part,i)=>[part.slice(1,-1),declared[i]]).filter(([v])=>v);
    if (nonempty.length && nonempty.every(([v])=>v===nonempty[0][0])) [value,type]=nonempty[0];
  }
  if (/^'[^']*'$/u.test(value) && type.startsWith('string')) return {defaultValue:value.slice(1,-1)};
  if (value==='fn:Eval(fn:Extension(WTPDF,None))' && row.key==='NoteType') return {defaultValue:{kind:'name',value:'None'}};
  if (value==='@CropBox') return {inheritedDefaults:['CropBox','MediaBox']};
  if (/^\[DeviceRGB [01] [01] [01]\]$/u.test(value))
    return {defaultValue:[{kind:'name',value:'DeviceRGB'},...value.slice(11,-1).trim().split(' ').map(Number)]};
  if (/^@(CA|N|MediaBox|Range|Rect|XN)$/u.test(value)) {
    return {defaultFrom:{owner,path:[...path,value.slice(1)]},...(value==='@CA'?{defaultValue:1}:{})};
  }
  if(value==='[false false]') return {defaultValue:[false,false]};
  if(value==='[None None]')return {defaultValue:[{kind:'name',value:'None'},{kind:'name',value:'None'}]};
  if (value==='fn:ImplementationDependent()' && ['NumCopies','Duplex','PrintPageRange'].includes(row.key)) return {};
  if (!value) return {};
  if (/^-?\d+(?:\.\d+)?$/u.test(value)) return {defaultValue:Number(value)};
  if (/^(?:true|false)$/u.test(value)) return {defaultValue:value==='true'};
  if (/^\[(?:-?[\d.]+(?: +-?[\d.]+)*)?\]$/u.test(value) && /array|rectangle|matrix/u.test(row.type))
    return {defaultValue:value==='[]' ? [] : value.slice(1,-1).split(/ +/u).map(Number)};
  if (type==='name' && /^[A-Za-z][A-Za-z0-9_.-]*$/u.test(value)) return {defaultValue:{kind:'name',value}};
  throw new Error('contextual default '+value);
}
function alternative(row,choice) {
  const types={'name-tree':'dictionary','number-tree':'dictionary',bitmask:'integer',
    'string-byte':'string'};
  const type=types[choice.kind] ?? choice.kind;
  const indirect={direct:'forbidden',indirect:'required'}[choice.reference];
  assert.ok(typeof choice.reference==='string','unresolved reference form');
  const values=choice.values?.map(v=>['number','integer'].includes(type) ? Number(v) : type==='boolean' ? v==='true' : v);
  const limits=row.key==='ca' && row.defaultValue==='@CA' && type==='number' ? {minimum:0,maximum:1} : {};
  return {type,...(indirect ? {indirect} : {}),...(values ? {values} : {}),...limits};
}
function attributeValues(key,version) {
  if(key==='WritingMode') return version>=2? ['LrTb','RlTb','TbRl','TbLr','LrBt','RlBt','BtRl','BtLr']:['LrTb','RlTb','TbRl'];
  if(key==='ListNumbering') return ['None','Disc','Circle','Square','Ordered','Decimal','UpperRoman','LowerRoman','UpperAlpha','LowerAlpha',
    ...(version>=2?['Unordered','Description']:[])];
  if(key==='NoteType') return ['Footnote','Endnote','None'];
  if(key==='Type' && version>=2) return ['Pagination','Layout','Page','Inline'];
}
function attributeCondition(key) {
  const owner=['RowSpan','ColSpan'].includes(key)?'Table':key==='NoteType'?'FENote':key==='ListNumbering'?'List':
    ['Type','Contents'].includes(key)?'Artifact':'Layout';
  const is=equals=>({key:'O',equals});
  return owner==='FENote'?is(owner):{all:[{key:'O'},{any:[is(owner),{not:{
    any:['List','Table','PrintField','Artifact','Layout','FENote'].map(is)}}]}]};
}
function origin(node) {
  const source=node.source;
  assert.ok(source?.objectSpan || source?.decodedSpan || source?.valueSpan,'no object span');
  return source;
}
function describe(value) {
  const normalized=canonical(value);
  const content=JSON.stringify(normalized);
  assert.ok(content,'no effective value');
  return {sha256:sha(content),...(content.length>1400 ? {length:content.length} : {value:normalized})};
}

export async function fieldTrials({
  report, targets, verify, priority, collections = false, dependencies = false, conditions = false,
  ancestorMap, signedMode = false, containers, alternates = false, attributes = false,
}) {
  const {parsePdfDocumentAst:parse,compilePdfDocumentAst:compile,applyPdfDocumentAstMutation:apply}=await engine('document/pdfDocumentAst');
  const {readPdfAstField:read,validatePdfAstFields:validate}=await engine('document/pdfAstFields');
  const {createPdfIncrementalUpdate:forge}=await installed('document/dist/pdf/document/pdfIncrementalUpdate.js');
  const {countPdfSignatures}=await engine('editing/pdfSignatureEditingPolicy');
  const {extractPdfAcroFormFields:fields}=await engine('document/pdfAcroformStructure');
  const {annotationEntryRequired}=await engine('document/pdfAnnotationRequirements');
  const {createPdfAnnotationSnapshot}=await engine('document/pdfAnnotationStructure');
  const {pdfSignatureCoverage}=await engine('document/pdfSignatureCoverage');
  const {pdfSignatureRules}=await engine('document/pdfSignatureDeclarations');
  const {createPdf2DocumentSession}=await engine('editing/pdfDocumentSession');
  const {planPdfCompilation}=await engine('document/pdfDocumentCompiler');
  assert.ok(targets.length,'No targets for '+priority);
  assert.equal(new Set(targets.map(row=>row.id)).size,targets.length);
  for (const target of targets) assert.match(target.id,/^PDF-S\d+-\d+$/u);
  const wanted=new Map(targets.map(x=>[keyOf(x.schema,x.key),x]));
  assert.equal(wanted.size, targets.length, 'Duplicate schema and key');
  const passing=new Set(),pending=new Map();
  const dir=join(report,'trials');
  mkdirSync(join(dir,'files'),{recursive:true});
  const disk=bytes=>{
    const hash=sha(bytes),file=join(dir,'files',hash+'.pdf');
    if (!existsSync(file)) writeFileSync(file,bytes);
    const saved=readFileSync(file);
    assert.equal(sha(saved),hash);
    return {saved,hash};
  };
  function open(ast,sample,bytes) {
    const file=basename(sample.path,'.pdf');
    const signed=signedMode && countPdfSignatures(ast.model);
    let protection;
    const groups=new Map();
    function problem(t,why) {
      const error=why instanceof Error ? why.message : String(why);
      if (!pending.has(t.id)) pending.set(t.id,[]);
      const list=pending.get(t.id);
      if (list.length<5 && !list.some(x=>x.error===error))
        list.push({file,error:error.slice(0,340),trace:why?.stack?.split('\n')[1]?.trim()});
    }
    function observe(found) {
      const {schema,row,at,context,checks,choices}=found;
      const typed=context.frame.parent?.definition?.name==='IndependentContainer';
      if (containers && !typed) return;
      const tuple=Array.isArray(context.frame.value);
      const key=tuple ? Number(found.key) : found.key;
      const target=wanted.get(keyOf(schema,row.key));
      if (signedMode && !signed) return;
      if (!target || passing.has(target.id)) return;
      const signatureMember=signed && (schema==='Signature'||schema==='DocTimeStamp');
      const cert=signatureMember && schema==='Signature' && key==='Cert';
      const annotation=conditions && schema.startsWith('Annot') && ['AP','AS','IRT'].includes(key) &&
        row.required?.startsWith('fn:IsRequired(');
      if (conditions && !annotation) return;
      const ancestor=ancestorMap?.[sample.sha256]?.descriptors.find(d=>d.schema===schema && at.container===d.leaf+':0');
      if (ancestorMap && (!ancestor || row.inherited!=='TRUE')) return;
      if (!ancestor && !annotation && target.preferred.length && !target.preferred.includes(file) && !alternates) return;
      try {
        if (!at.container || !typed && !collections && (row.key.includes('*') || tuple)) throw Error('requires trailer, wildcard or array case');
        const dynamic=!typed && context.frame.definition.rows.some(r=>r.key==='*');
        if (dynamic && !collections && !['DocInfo','ColorSpaceMap','Data','DPM','Solidities','CollectionSchema',
          'DictionaryOfFunctions','HalftoneType5','Extensions'].includes(schema)) throw Error('dictionary with dynamic keys');
        const attribute=attributes && schema==='StructureAttributesDict';
        if ((!ancestor && !attribute && row.inherited!=='FALSE') || (!dependencies && !annotation && !cert && !['TRUE','FALSE'].includes(row.required))) throw Error('requires inheritance or both conditional branches');
        if (['XRefStream','ObjectStream','LinearizationParameterDict'].includes(schema)) throw Error('physical container');
        if (checks.some(c=>c.result==='unresolved' || c.result==='fail')) throw Error('unresolved constraint');
        if (ast.model.security.encrypted || sample.authenticated || ast.source.crossReferenceRepairs.length ||
            ast.pageTreeRepairs.length || ast.model.dictionaryConflicts.length) throw Error('protected or recovered source');
        const choice=choices().find(c=>!c.link || c.link==='[]' || c.match);
        if (!choice) throw Error('unresolved child link');
        const owner=refOf(at.container);
        const node=ast.objectNodes.get(label(owner));
        const path=locate(node.value,context.frame.value);
        assert.ok(path,'owner binding');
        if (annotation && (path.length || !annotationEntryRequired(ast.model,node.value.entries,key))) return;
        const required=row.required==='TRUE';
        const mandatory=context.frame.definition.rows.filter(r=>r.required==='TRUE' && /^\d+\*?$/u.test(r.key));
        const minimum=mandatory.length ? Math.max(...mandatory.map(r=>parseInt(r.key,10)))+1 : 0;
        const dependency=dependencies?dependencyRules(schema,row):{};
        const precision=schema==='NumberFormat' && key==='D';
        const mode=precision ? context.resolve(context.frame.value.entries.F)?.value??'D' : undefined;
        const rule={owner,path:[...path,key],required,...dependency,
          ...(typed && collections && schema==='ArrayOfArraysXPTSValues'?{countLike:{owner,path:['Names']}}:{}),
          ...(typed && collections && schema==='ArrayOfNamesForEnforce'
            ? {forbiddenWhen:{address:{owner,path:['PrintScaling']},name:'AppDefault'}}:{}),
          ...(collections && schema==='LabRangeArray'?{bounds:key%2 ? {atLeast:String(key-1)}:{atMost:String(key+1)}}:{}),
          ...(collections && schema==='ArrayOf_4NumbersColorAnnotation' && key===1?{memberLengths:[3,4]}:{}),
          ...(attribute && key!=='O' ? {applicableWhen:attributeCondition(key)}:{}),
          ...(signatureMember ? {signatureMember:true} : {}),
          ...(schema==='Signature' && key==='SubFilter' ? {standardSignatureFilter:true} : {}),
          ...(choice.leaves?{tree:choice.kind}:{}),
          ...(key==='Length' && !path.length && node.value.kind==='stream'?{streamLength:true}:{}),...(annotation?{requiredForAnnotation:key}:{}),...(tuple && required ? {minimumLength:minimum} : {}),
          ...(required ? {} : precision ? {defaultValue:mode==='F'?16:100} : fieldDefault(row,owner,path)),
          ...(ancestor ? {inheritParent:true,...(key==='DA'?{inheritedFrom:[{owner:refOf(ancestor.acroform+':0'),path:['DA']}]}:{})} : {}),
          alternatives:[{...alternative(row,choice),
            ...(['RequirementsSTEP','RequirementsEncryption','RequirementsEnableJavaScripts'].includes(schema)&&key==='Penalty'?{minimum:0,maximum:100}:{}),
            ...(schema==='RichMediaInstance'&&key==='Scene'||schema==='RichMediaAnimation'&&key==='AO'?{minimum:0}:{}),
            ...(schema==='AAPL_ST'&&key==='Radius'?{minimum:Number.MIN_VALUE}:{}),
            ...(schema==='ViewerPreferences'&&key==='NumCopies'?{minimum:1}:{}),
            ...(schema==='ViewerPreferences'&&key==='NonFullScreenPageMode'?{values:['UseNone','UseOutlines','UseThumbs','UseOC',...(at.version>=2?['UseAttachments']:[])]}:{}),
            ...(precision?{minimum:1,...(mode==='D'?{multipleOf:10}:{})}:{}),
            ...(schema==='MicrosoftWindowsLaunchParam'&&key==='O'?{values:['open','print']}:{}),
            ...(schema==='MediaPermissions'&&key==='TF'?{values:['TEMPNEVER','TEMPALWAYS','TEMPEXTRACT','TEMPACCESS']}:{}),
            ...(schema==='BorderEffect'&&key==='I'?{minimum:0,maximum:2}:{}),
            ...(schema==='CollectionSplit'&&key==='Position'?{minimum:0,maximum:100}:{}),
            ...(['FilterFlateDecode','FilterLZWDecode'].includes(schema)&&key==='BitsPerComponent'?
              {values:at.version>=1.5?[1,2,4,8,16]:[1,2,4,8]}:{}),
            ...(['FilterFlateDecode','FilterLZWDecode'].includes(schema)&&['Columns','Colors'].includes(key)?
              {minimum:1,...(key==='Colors'&&at.version<1.3?{maximum:4}:{})}:{}),
            ...(schema==='FilterCCITTFaxDecode'&&key==='DamagedRowsBeforeError'?{minimum:0}:{}),
            ...(schema==='Projection'&&key==='FOV'?{minimum:0,maximum:180}:{}),
            ...(schema==='Projection'&&(key==='OS'||key==='PS'&&choice.kind==='number') ||
                schema==='RichMediaAnimation'&&key==='Speed' ||schema==='3DAnimationStyle'&&key==='TM'?{minimum:Number.MIN_VALUE}:{}),
            ...(schema==='CollectionField'&&key==='Subtype'&&at.version===2?
              {values:['S','D','N','F','Desc','ModDate','CreationDate','Size','CompressedSize']}:{}),
            ...(schema==='RichMediaInstance'&&key==='Subtype'&&at.version===2?{values:['3D','Sound','Video']}:{}),
            ...(schema==='3DStream'&&key==='Subtype'&&at.version===2 && !context.extensions?.get('ISO_TS_24064')?
              {values:['U3D','PRC']}:{}),
            ...(attribute && attributeValues(key,at.version)?{values:attributeValues(key,at.version)}:{}),
            ...(attribute && ['RowSpan','ColSpan'].includes(key)?{minimum:1}:{}),
            ...(attribute && ['TextDecorationThickness','BorderThickness'].includes(key) && choice.kind==='number'?{minimum:0}:{}),
            ...(signatureMember || dependency.indirectBefore?{indirect:undefined}:{}),
            ...(signatureMember && key==='Prop_AuthTime'?{minimum:0}:{}),
            ...(schema==='DocTimeStamp' && key==='V'?{values:[0]}:{}),
            ...(dependencies && (schema==='OptContentZoom' ||
              schema==='TargetEmbedded' && ['A','P'].includes(key) && choice.kind==='integer')?{minimum:0}:{}),
            ...(collections && schema==='ArrayOfArraysPaths'?{itemCounts:[2,6]}:{}),
            ...(collections && schema==='ArrayOfPages'?{child:{key:'SeparationInfo'}}:{}),
            ...(collections && schema==='ArrayOfURLs'?{child:{key:'FS',equals:'URL'}}:{}),
            ...(collections && ['ArrayOfCIP4_FinishedDimensions','GammaArray','Solidities','ArrayOf_4NumbersColorAnnotation'].includes(schema)
              ? {minimum:schema==='ArrayOfCIP4_FinishedDimensions'?Number.MIN_VALUE:0,
                ...(['Solidities','ArrayOf_4NumbersColorAnnotation'].includes(schema)?{maximum:1}:{})}:{}),
            ...(key==='UserUnit' && schema==='PageObject'?{minimum:Number.MIN_VALUE}:{}),
            ...(key==='Count' && schema==='PageTreeNode'?{minimum:1}:{}),
            ...(key==='Count' && schema==='PageTreeNodeRoot'?{minimum:0}:{}),
            ...(key==='Kids' && schema==='PageTreeNode'?{minItems:1}:{})}],...availability(row,schema)};
        const result=read(ast,rule);
        assert.equal(result.origin,'local',JSON.stringify(result.diagnostic));
        assert.equal(result.version,at.version);
        assert.deepEqual(result.value,found.resolved);
        assert.deepEqual(result.raw,found.child);
        const groupKey=JSON.stringify([at.container,path]);
        if (!groups.has(groupKey)) groups.set(groupKey,{owner,node,path,items:new Map(),typed,tuple,dynamic});
        if ((typed || collections) && groups.get(groupKey).items.has(target.id)) return;
        groups.get(groupKey).items.set(target.id,{target,key,rule,row,at,checks,choice,ancestor,
          before:{...describe(result.value),raw:describe(result.raw),type:result.type,indirect:result.indirect,
            origin:result.origin,version:result.version,source:origin(node)}});
      } catch(e) {problem(target,e)}
    }
    function adverse(item,group,mode) {
      const {owner,node,path}=group;
      const {rule,row,key}=item;
      const missing=mode==='omit';
      const original=read(ast,rule);
      const extra=[];
      let replacement;
      if (mode==='reference-form') {
        const alt=rule.alternatives[0];
        if (alt.indirect==='required' || rule.indirectBefore && original.version<rule.indirectBefore) replacement=original.value;
        else {
          replacement=refOf(ast.model.trailer.entries.Size+':0');
          assert.ok(!ast.objectNodes.has(label(replacement)));
          extra.push({ref:replacement,value:original.raw});
        }
      }
      if (mode==='unresolved-reference') {
        replacement=refOf((ast.model.trailer.entries.Size+10)+':0');
        assert.ok(!ast.objectNodes.has(label(replacement)));
      }
      if (mode==='tree') {
        const invalid={kind:'dict',entries:rule.tree==='name-tree'?{Names:['dangling']}:{Nums:[1]}};
        if (original.indirect) {
          replacement=refOf(ast.model.trailer.entries.Size+':0');
          extra.push({ref:replacement,value:invalid});
        } else replacement=invalid;
      }
      if (mode==='stream-length') replacement=original.value===0?2:0;
      if (mode==='value'||mode==='bounds'||mode==='count') {
        if (mode==='bounds') replacement='atMost' in rule.bounds?1000:-1000;
        else if (rule.alternatives[0].child) {
          const fields={...original.value.entries};
          delete fields[rule.alternatives[0].child.key];
          replacement={kind:'dict',entries:fields};
        }
        else replacement=original.type==='array'?[]:original.type.startsWith('string')?'XXOutsideEnumeration':original.type==='name' ? {kind:'name',value:'XXOutsideEnumeration'} : -987654;
        if (original.indirect) {
          const ref=refOf(ast.model.trailer.entries.Size+':0');
          extra.push({ref,value:replacement});
          replacement=ref;
        }
      }
      const mutation={objects:[{ref:owner,value:edit(node.value,path,dict=>{
        if (mode==='member-length') dict.splice(2);
        else if (missing && Array.isArray(dict)) {
          if (rule.required) dict.splice(key,1);
          else dict.splice(item.omitFrom ?? key);
        } else if (missing) delete dict[key];
        else if (replacement!==undefined) dict[key]=replacement;
        else if (!row.type.includes('boolean')) dict[key]=false;
        else if (!row.type.includes('name')) dict[key]={kind:'name',value:'XXInvalid'};
        else dict[key]='invalid type';
      })},...extra]};
      if (mode==='mutually-exclusive') {
        mutation.objects[0].value=edit(node.value,[],dict=>{dict.PrintScaling={kind:'name',value:'AppDefault'}});
      }
      if (missing && item.ancestor) {
        // Isolate absence on the complete path as well as omission on the
        // leaf alone. Keep branches outside the trial self-contained.
        let source=node.value.entries.Parent;
        while (source) {
          const parent=ast.model.resolve(source);
          if (Object.hasOwn(parent.entries,key))
            mutation.objects.push({ref:source,value:edit(parent,[],dict=>{delete dict[key]})});
          source=parent.entries.Parent;
        }
        for (const fallback of rule.inheritedFrom ?? []) {
          const dict=ast.model.resolve(fallback.owner);
          mutation.objects.push({ref:fallback.owner,value:edit(dict,[],values=>{delete values[key]})});
        }
      }
      const structural=['PageTreeNode','PageTreeNodeRoot','Catalog','PageObject'].includes(item.target.schema)
        && ['Pages','Count','Parent','Type','Kids','UserUnit'].includes(key);
      const expected=missing ? rule.required || rule.requiredForAnnotation || original.member?.required || original.triggered ? rule.minimumLength ? 'pdf-field.short-array' : 'pdf-field.missing-required' : undefined
        : mode==='wrong-type' ? 'pdf-field.type' : 'pdf-field.'+mode;
      let diskInput;
      if (expected) {
        assert.throws(()=>apply(ast,mutation,[rule]),{code:expected});
        const before=read(ast,rule);
        assert.equal(before.origin,'local');
        assert.deepEqual(describe(before.value),{sha256:item.before.sha256,
          ...('value' in item.before ? {value:item.before.value} : {length:item.before.length})});
        if (rule.streamLength && ['omit','wrong-type','stream-length'].includes(mode)) {
          // A regular compiler always repairs /Length. Corrupt only the token
          // on a test copy of a valid incremental revision, keeping xref offsets.
          const bad=forge(ast.model,{objects:[{ref:owner,value:node.value}]});
          const offset=bad.indexOf(label(owner)+' obj',bytes.length,'latin1');
          assert.ok(offset>=bytes.length);
          const keyword=bad.indexOf('\nstream\n',offset,'latin1');
          assert.ok(keyword>offset);
          const header=bad.toString('latin1',offset,keyword);
          const matches=[...header.matchAll(/\/Length \d+(?=[ \n>])/gu)];
          assert.equal(matches.length,1);
          const [{0:token,index}]=matches;
          assert.equal(token,'/Length '+original.value);
          const at=offset+index;
          const invalid=mode==='omit'?'/XXLen_ '+original.value:mode==='wrong-type'?'/Length[]':'/Length '+replacement;
          assert.ok(invalid.length<=token.length);
          bad.write(invalid.padEnd(token.length),at,'latin1');
          const {saved,hash}=disk(bad);
          const reject=strictSyntax=>{
            let fail;
            try {parse(saved,{strictSyntax,repairPageTree:false,fieldRules:[rule],strictFields:strictSyntax});}
            catch(e){fail=e;}
            assert.equal(fail?.name,'PdfSyntaxError',fail?.message);
            assert.match(fail.message,/stream Length/);
            assert.deepEqual(fail.streamObject,{objectNumber:owner.objectNumber,generationNumber:owner.generationNumber,offset});
            return {message:fail.message,code:fail.code,offset:fail.offset,object:fail.streamObject};
          };
          return {sha256:hash,strict:expected,editorRejected:true,source:{at,token,invalid},syntax:reject(true),loose:reject(false)};
        }
        diskInput=disk(forge(ast.model,mutation));
      } else {
        // Negative signed specimens are parser probes. They must never be
        // published as edits, or mistaken for valid signed output.
        if (signed) diskInput=disk(forge(ast.model,mutation));
        else {
        const absent=apply(ast,mutation,[rule]);
        assert.ok(absent.revision>ast.revision);
        diskInput=disk(compile(absent));
        }
      }
      const options={repairPageTree:false,strictSyntax:true,strictPageTree:!expected,fieldRules:[rule]};
      if (structural && expected) {
        const reject=strict=>{
          try {
            const tree=parse(diskInput.saved,{...options,strictPageTree:strict,strictFields:strict});
            assert.equal(read(tree,rule).diagnostic?.code,expected);
            assert.ok(tree.diagnostics.some(d=>d.code===expected));
            return {code:expected,warning:true};
          } catch(e) {
            if (e.code===expected) return {code:e.code,detail:e.detail};
            assert.equal(e.code,'pdf-pages.invalid-field',e.message);
            assert.equal(e.key,key);
            assert.equal(e.objectRef,item.target.schema==='Catalog'?'Catalog':label(owner).replace(' ',':'));
            return {code:e.code,object:e.objectRef,key:e.key,message:e.message};
          }
        };
        const strict=reject(true),loose=reject(false);
        assert.ok(!strict.warning);
        return {sha256:diskInput.hash,strict:strict.code,editorRejected:true,editorCode:expected,structural:strict,loose};
      }
      const parsed=parse(diskInput.saved,options);
      assert.deepEqual(parsed.source.crossReferenceRepairs,[]);
      const result=read(parsed,rule);
      const tolerant=validate(parsed,[rule]);
      if (expected) {
        assert.equal(result.diagnostic?.code,expected);
        if (missing && rule.requiredForAnnotation) {
          const annotation=createPdfAnnotationSnapshot(parsed.model,owner,{});
          assert.ok(annotation.missingRequiredEntries.includes(key));
        }
        assert.ok(parsed.diagnostics.some(d=>d.code===expected && JSON.stringify(d.detail.path)===JSON.stringify(rule.path)));
        assert.throws(()=>parse(diskInput.saved,{...options,strictFields:true}),{code:expected});
        assert.deepEqual(tolerant,[{code:expected,owner,path:rule.path}]);
        assert.throws(()=>validate(parsed,[rule],true),{code:expected});
        return {sha256:diskInput.hash,strict:expected,diagnostic:tolerant[0],editorRejected:true,
          source:origin(parsed.objectNodes.get(label(owner)))};
      }
      parse(diskInput.saved,{...options,strictFields:true});
      assert.deepEqual(tolerant,[]);
      assert.deepEqual(validate(parsed,[rule],true),[]);
      assert.equal(result.origin,rule.defaultFrom || rule.inheritedDefaults || Object.hasOwn(rule,'defaultValue') ? 'default' : 'absent');
      let fallback=rule.defaultValue,via;
      if(rule.inheritedDefaults) {
        const page=parsed.model.getPages().find(p=>label(p.pageRef)===label(owner));
        assert.ok(page);
        via=result.address;
        assert.ok(rule.inheritedDefaults.includes(via.path[0]));
        fallback=page.cropBox;
        assert.deepEqual(page[key[0].toLowerCase()+key.slice(1)],fallback);
      }
      if(rule.defaultFrom) {
        const {path:keys}=rule.defaultFrom;
        const raw=keys.reduce((v,k)=>entries(v)[k],parsed.model.resolve(owner));
        if(raw!=null) {
          via=keys;
          fallback=parsed.model.resolve(raw);
          assert.deepEqual(result.address,rule.defaultFrom);
        }
        assert.notEqual(fallback,undefined,'no default source in this fixture');
        if(key==='ca' && !path.length) {
          const snapshot=createPdfAnnotationSnapshot(parsed.model,owner,{});
          assert.equal(snapshot.fillOpacity??1,fallback);
        }
        if(key==='R'||key==='D')assert.ok(['dict','stream'].includes(fallback.kind));
      }
      assert.deepEqual(result.value,fallback);
      return {sha256:diskInput.hash,origin:result.origin,via,value:via && result.value?.kind==='stream'?describe(result.value):result.value,
        source:origin(parsed.objectNodes.get(label(owner)))};
    }
    function checkSignature(item,group,reference) {
      const {owner,node}=group;
      const {key,rule,checks}=item;
      const raw=node.value.entries;
      const id=label(owner);
      const original=read(ast,rule);
      const range=raw.ByteRange;
      assert.equal(reference.strict,'pdf-field.reference-form');
      assert.equal(original.member.direct,true);
      assert.ok(!original.indirect);
      const coverage=pdfSignatureCoverage(ast.model,id,range);
      assert.ok(coverage);
      const sig={range,member:original.member,coverageEnd:coverage.end};
      // Structural controls only. No such synthetic input may be accepted as
      // a signed revision, even when its field has the correct type.
      function control(change,extra=[]) {
        const probe=disk(forge(ast.model,{objects:[{ref:owner,value:edit(node.value,[],change)},...extra]}));
        const tree=parse(probe.saved,{strictSyntax:true,strictFields:true,strictPageTree:true,fieldRules:[rule]});
        assert.deepEqual(tree.source.crossReferenceRepairs,[]);
        const dict=tree.objectNodes.get(id).value;
        assert.ok(!pdfSignatureCoverage(tree.model,id,dict.entries.ByteRange));
        return {hash:probe.hash,result:read(tree,rule),rules:pdfSignatureRules(tree.model,id,dict,true)};
      }
      if (key!=='ByteRange') {
        const pointer=refOf(ast.model.trailer.entries.Size+':0');
        const {hash,result}=control(e=>{delete e.ByteRange;e[key]=pointer},[{ref:pointer,value:original.value}]);
        assert.equal(result.member.direct,false);
        assert.equal(result.indirect,true);
        assert.deepEqual(result.value,original.value);
        sig.withoutRange=hash;
      } else {
        for (const [type,invalid] of [['odd',[0,1,2]],['negative',[0,-1,2,3]],['fractional',[0,1.5,2,3]]]) {
          const mutation={objects:[{ref:owner,value:edit(node.value,[],dict=>{dict.ByteRange=invalid})}]};
          assert.throws(()=>apply(ast,mutation,[rule]),{code:'pdf-field.value'});
          const probe=disk(forge(ast.model,mutation));
          assert.throws(()=>parse(probe.saved,{strictFields:true,fieldRules:[rule]}),{code:'pdf-field.value'});
          sig[type]=probe.hash;
        }
      }
      if (key==='Contents') {
        const [start,end]=range.slice(1,3);
        assert.equal(ast.model.security.encrypted,false);
        assert.deepEqual(coverage.contents,Buffer.from(original.value,'latin1'));
        const literal=Buffer.from(bytes);
        assert.equal(literal[start],60);
        assert.equal(literal[end-1],62);
        literal[start]=40;literal[end-1]=41;
        const probe=disk(literal);
        const other=parse(probe.saved,{strictSyntax:true,strictPageTree:true});
        assert.deepEqual(other.source.crossReferenceRepairs,[]);
        assert.ok(!pdfSignatureCoverage(other.model,id,range));
        sig.literal=probe.hash;
        sig.contentsHash=sha(coverage.contents);
      }
      if (checks.some(c=>c.expression.includes('fn:Ignore('))) {
        const ignored=original.member.ignored;
        const timestamp=raw.SubFilter?.value==='ETSI.RFC3161';
        const {hash,result,rules}=control(e=>{
          e.Type={kind:'name',value:timestamp?'Sig':'DocTimeStamp'};
          e.SubFilter={kind:'name',value:timestamp?'adbe.pkcs7.detached':'ETSI.RFC3161'};
        });
        assert.deepEqual(result.value,original.value);
        if (key==='R') assert.ok(ignored && result.member.ignored);
        else assert.equal(ignored,!result.member.ignored);
        const timestampRules=timestamp?pdfSignatureRules(ast.model,id,node.value,true):rules;
        assert.deepEqual(timestampRules,{kind:'timestamp',fieldLocks:[]});
        sig.switched=hash;
        sig.switchedMember=result.member;
        sig.timestampRules=timestampRules;
      }
      if (rule.standardSignatureFilter) {
        const root=ast.model.trailer.entries.Root;
        const catalog=ast.model.resolve(root);
        assert.equal(original.version,1.7);
        const target=edit(node.value,[],e=>{e.SubFilter={kind:'name',value:'ETSI.CAdES.detached'}});
        const options={fieldRules:[rule],strictSyntax:true,strictPageTree:true};
        for (const enabled of [false,true]) {
          const value=edit(catalog,[],e=>{
            delete e.Extensions;
            if (enabled) e.Extensions={kind:'dict',entries:{ESIC:{kind:'dict',entries:{
              BaseVersion:{kind:'name',value:'1.7'},ExtensionLevel:1,
            }}}};
          });
          const input=disk(forge(ast.model,{objects:[{ref:root,value},{ref:owner,value:target}]}));
          const tree=parse(input.saved,options);
          assert.deepEqual(tree.source.crossReferenceRepairs,[]);
          assert.equal(tree.model.resolve(owner).entries.SubFilter.value,'ETSI.CAdES.detached');
          const guarded=read(tree,rule);
          if (enabled) {
            assert.equal(guarded.origin,'local');
            parse(input.saved,{...options,strictFields:true});
            sig.pades=input.hash;
          } else {
            assert.equal(guarded.diagnostic?.code,'pdf-field.version');
            assert.ok(tree.diagnostics.some(x=>x.code==='pdf-field.version'));
            assert.throws(()=>parse(input.saved,{...options,strictFields:true}),{code:'pdf-field.version'});
            sig.noPades=input.hash;
          }
        }
      }
      if (key==='Cert') {
        assert.ok(original.member.required);
        const {hash,result}=control(e=>{delete e.Cert;e.SubFilter={kind:'name',value:'adbe.pkcs7.detached'}});
        assert.equal(result.origin,'absent');
        sig.certOptional=hash;
      }
      return sig;
    }
    function checkConditional(item,group) {
      const {rule,key}=item;
      const {owner,node}=group;
      const {entries:e}=node.value;
      assert.ok(annotationEntryRequired(ast.model,e,key));
      const positive=createPdfAnnotationSnapshot(ast.model,owner,{});
      const off={...e};
      const trigger={AP:'Rect',AS:'AP',IRT:'RT'}[key];
      if (key==='AP') {
        assert.ok(positive.appearance?.normal?.length);
        const [x,y]=ast.model.resolve(e.Rect);
        off.Rect=[x,y,x,y];
      } else if (key==='IRT') {
        assert.ok(positive.inReplyToRef);
        assert.ok(['Group','R'].includes(positive.replyType));
        delete off.RT;
      } else {
        const streams={};
        const state=ast.model.resolve(e.AS)?.value;
        const ap=ast.model.resolve(e.AP);
        const keys=Object.keys(ap.entries).filter(k=>['N','R','D'].includes(k));
        for (const k of keys) {
          const v=ast.model.resolve(ap.entries[k]);
          const source=v.kind==='stream'?ap.entries[k]:v.entries[state];
          assert.ok(source && ast.model.resolve(source)?.kind==='stream','unmapped state '+k);
          streams[k]=source;
        }
        off.AP={kind:'dict',entries:streams};
        assert.ok(streams.N);
      }
      assert.ok(!annotationEntryRequired(ast.model,off,key));
      const inactive=apply(ast,{objects:[{ref:owner,value:{kind:'dict',entries:off}}]},[rule]);
      const copy=disk(compile(inactive));
      const options={strictSyntax:true,strictFields:true,fieldRules:[rule],strictPageTree:true,repairPageTree:false};
      const neutral=parse(copy.saved,options);
      const preserved=read(neutral,rule);
      assert.equal(preserved.origin,'local');
      assert.equal(describe(preserved.raw).sha256,item.before.raw.sha256);
      const value=edit(neutral.model.resolve(owner),[],dict=>{delete dict[key]});
      const absent=apply(neutral,{objects:[{ref:owner,value}]});
      const output=disk(compile(absent));
      const reopened=parse(output.saved,options);
      assert.equal(read(reopened,rule).origin,'absent');
      assert.ok(!annotationEntryRequired(reopened.model,reopened.model.resolve(owner).entries,key));
      const after=createPdfAnnotationSnapshot(reopened.model,owner,{});
      assert.ok(!after.missingRequiredEntries?.includes(key));
      if (key==='AS') {
        assert.equal(after.appearanceState,undefined);
        assert.equal(after.appearance.normal.length,1);
      }
      if (key==='IRT') assert.equal(after.inReplyToRef,undefined);
      if (key==='AP') assert.equal(after.appearance,undefined);
      const restored=edit(value,[],dict=>{dict[trigger]=e[trigger]});
      assert.throws(()=>apply(reopened,{objects:[{ref:owner,value:restored}]}),{code:'pdf-field.missing-required'});
      return {trigger,original:canonical(e[trigger]),replacement:canonical(off[trigger]),on:true,off:false,
        neutral:copy.hash,output:output.hash,strictAbsent:true,reactivationRejected:true,
        source:origin(reopened.objectNodes.get(label(owner))),positive,after};
    }
    function checkInheritance(item,group) {
      const {ancestor,rule,key}=item;
      const {owner,node}=group;
      const parent=refOf(ancestor.parent+':0');
      const parentNode=ast.objectNodes.get(label(parent));
      const property={FT:'type',DA:'defaultAppearance',Ff:'flags',V:'value',DV:'defaultValue',
        MaxLen:'maxLength',I:'selectedIndexes',TI:'topIndex',Opt:'options',
        MediaBox:'mediaBox',CropBox:'cropBox',Rotate:'rotation',Resources:'resources'}[key];
      assert.ok(property,'missing field projection');
      const form=(tree,n)=>fields(tree.model).find(f=>f.ref===n+':0');
      const page=(tree,n)=>tree.model.getPages().find(p=>p.pageRef.objectNumber===n);
      const select=(tree,n)=>ancestor.page ? page(tree,n) : form(tree,n);
      const sibling=tree=>select(tree,ancestor.sibling)[property];
      const inspect=(tree,inherited)=>{
        const result=read(tree,rule);
        assert.equal(result.origin,inherited ? 'inherited' : 'local');
        const at=inherited ? parent : owner;
        assert.deepEqual(result.address.owner,at);
        assert.deepEqual(result.value,tree.model.resolve(tree.model.resolve(at).entries[key]));
        const actual=select(tree,ancestor.page ?? ancestor.leaf);
        assert.ok(actual && actual[property]!==undefined,'missing effective '+property);
        if (ancestor.page) {
          assert.deepEqual(actual.inheritance.attributes[key].objectRef,at);
          assert.deepEqual(actual[property],result.value);
        } else if (inherited) {
          assert.deepEqual(actual[property],form(tree,ancestor.parent)[property]);
        }
        assert.deepEqual(sibling(tree),sibling(ast));
        return {property,value:canonical(actual[property]),sibling:canonical(sibling(tree)),
          address:result.address,source:result.source,raw:describe(result.raw),effective:describe(result.value)};
      };
      const local=inspect(ast,false);
      // Parent traversal must stop at a cycle, a broken generation, and a
      // direct dictionary. A valid sibling may not rescue a malformed edge.
      if (ancestor.acroform) {
        for (const [edge,code] of [[owner,'inheritance-cycle'],[{...parent,generationNumber:17},'unresolved-reference'],
          [{kind:'dict',entries:{}},'reference-form']]) {
          const value=edit(node.value,[],dict=>{delete dict[key];dict.Parent=edge});
          assert.throws(()=>apply(ast,{objects:[{ref:owner,value}]},[rule]),{code:'pdf-field.'+code});
        }
      }
      const drop={ref:owner,value:edit(node.value,[],dict=>{delete dict[key]})};
      const checked=parse(bytes,{strictSyntax:true,strictPageTree:true,repairPageTree:false,
        fieldRules:[rule],strictFields:true});
      const next=apply(checked,{objects:[drop]});
      const inherited=inspect(next,true);
      assert.equal(next.model.resolve(parent).entries[key]!==undefined,true);
      const output=disk(compile(next));
      const options={strictSyntax:true,strictPageTree:true,repairPageTree:false,fieldRules:[rule],strictFields:true};
      const reopened=parse(output.saved,options);
      const cold=inspect(reopened,true);
      assert.deepEqual({...cold,source:null},{...inherited,source:null});
      assert.equal(Object.hasOwn(reopened.model.resolve(owner).entries,key),false);
      const invalid={ref:parent,value:edit(parentNode.value,[],dict=>{dict[key]=false})};
      const code='pdf-field.type';
      assert.throws(()=>apply(next,{objects:[invalid]}),{code});
      assert.throws(()=>apply(reopened,{objects:[invalid]}),{code});
      const negative=disk(forge(ast.model,{objects:[drop,invalid]}));
      const observed=parse(negative.saved,{...options,strictFields:false,strictPageTree:false});
      const diagnostic=read(observed,rule).diagnostic;
      assert.equal(diagnostic.code,code);
      assert.deepEqual(diagnostic.owner,parent);
      assert.ok(observed.diagnostics.some(d=>d.code===code));
      assert.throws(()=>parse(negative.saved,{...options,strictPageTree:false}),{code});
      assert.deepEqual(inspect(ast,false),local);
      return {base:ancestorMap[sample.sha256].base,descriptor:ancestor,local,inherited:cold,output:output.hash,
        revision:next.revision,wrongParent:negative.hash,diagnostic};
    }
    function unavailable(item) {
      const {rule,before}=item;
      const extension=rule.extension??(item.row.since==='fn:Extension(AAPL,1.2)'?{baseVersion:'1.1'}:
        item.row.since.startsWith('fn:Extension(ISO_21812,') && rule.minVersion
          ? {baseVersion:rule.minVersion===2?'1.7':'1.6'}:undefined);
      if (!extension) return;
      const model=ast.model,root=model.trailer.entries.Root;
      const original=model.resolve(root);
      const entries={...original.entries};
      const prefix=extension.prefix;
      const disableVersion=rule.minVersion!==undefined && before.version>=rule.minVersion;
      const version=disableVersion
        ? (Number(ast.source.headerVersion)<rule.minVersion ? ast.source.headerVersion : extension.baseVersion)
        : ast.source.effectiveVersion;
      const catalogChanges=[];
      // Change the version only when the ordinary version branch suffices.
      // For an extension-only witness, remove solely its catalog declaration.
      if (disableVersion && entries.Version && Number(model.resolve(entries.Version).value)>Number(version)) {
        delete entries.Version;
        catalogChanges.push('Version');
      }
      if (prefix && entries.Extensions?.entries?.[prefix]!==undefined) {
        const declarations={...entries.Extensions.entries};
        const group=declarations[prefix];
        if (prefix==='ISO_' && Array.isArray(group)) {
          const retained=group.filter(value=>!extension.levels.includes(value.entries?.ExtensionLevel));
          assert.equal(retained.length,group.length-1);
          if(retained.length) declarations[prefix]=retained;
          else delete declarations[prefix];
        } else delete declarations[prefix];
        entries.Extensions={kind:'dict',entries:declarations};
        catalogChanges.push('Extensions/'+prefix);
      }
      if (extension.profile && !disableVersion) {
        if (entries.Metadata===undefined) throw Error('no profile declaration');
        delete entries.Metadata;
        catalogChanges.push('Metadata');
      }
      const lowered=Buffer.from(catalogChanges.length ? forge(model,{objects:[{ref:root,value:{...original,entries}}]}) : bytes);
      const header=ast.source.headerSpan;
      let headerChange;
      if (disableVersion && Number(ast.source.headerVersion)>Number(version)) {
        const offset=header.startOffset+5;
        assert.equal(lowered.subarray(offset,header.endOffset).toString(),ast.source.headerVersion);
        assert.equal(version.length,header.endOffset-offset);
        lowered.write(version,offset,'latin1');
        headerChange={offset,from:ast.source.headerVersion,to:version};
      }
      if (catalogChanges.length+(headerChange?1:0)!==1) throw Error('version guard needs an isolated declaration change');
      const {saved,hash}=disk(lowered);
      const options={repairPageTree:false,strictSyntax:true,strictPageTree:true,fieldRules:[rule]};
      const tolerant=parse(saved,options);
      assert.equal(Number(tolerant.source.effectiveVersion),Number(version));
      const denied=read(tolerant,rule);
      assert.equal(denied.diagnostic?.code,'pdf-field.version');
      assert.deepEqual(tolerant.diagnostics.find(d=>d.code==='pdf-field.version')?.detail,denied.diagnostic);
      assert.throws(()=>parse(saved,{...options,strictFields:true}),{code:'pdf-field.version'});
      // Ensure the test did not remove, redirect or alter the field being checked.
      const loose=read(tolerant,{...rule,minVersion:undefined,extension:undefined});
      assert.equal(loose.origin,'local');
      assert.equal(describe(loose.raw).sha256,before.raw.sha256);
      assert.equal(describe(loose.value).sha256,before.sha256);
      assert.throws(()=>apply(tolerant,{objects:[]}),{code:'pdf-field.version'});
      return {sha256:hash,version,headerChange,catalogChanges,diagnostic:denied.diagnostic,originalField:true};
    }
    function exerciseGroup(group,items) {
      const {owner,node,path,typed,tuple}=group;
      const schema=items[0].target.schema;
      const change=typed || collections || signed ? undefined : group.dynamic && schema==='HalftoneType5'
        ? ['Cyan','Magenta','Yellow','Black'].find(ink=>!Object.hasOwn(entries(node.value),ink)) : 'XXFieldProbe';
      const name=value=>({kind:'name',value});
      const probe=group.dynamic ? ({
        Extensions:{kind:'dict',entries:{Type:name('DeveloperExtensions'),BaseVersion:name('1.7'),ExtensionLevel:1}},
        DocInfo:'AST check',ColorSpaceMap:name('DeviceRGB'),DPM:true,Data:true,Solidities:.5,
        CollectionSchema:{kind:'dict',entries:{Subtype:name('S'),N:'AST check'}},
        DictionaryOfFunctions:{kind:'dict',entries:{FunctionType:2,Domain:[0,1],N:1}},
        HalftoneType5:{kind:'dict',entries:{HalftoneType:1,Frequency:90,Angle:45,SpotFunction:name('Round')}},
      })[schema]:true;
      let editDetail;
      const extra=[];
      const value=signed ? node.value : edit(node.value,path,dict=>{
        if (!typed && !collections) {
          assert.ok(change && probe!=null && !Object.hasOwn(dict,change));
          dict[change]=probe;
          return;
        }
        // A fixed array cannot acquire a private key. Change one permitted
        // value from direct to indirect form, keeping its resolved content.
        const scalar=items.find(i=>i.choice.reference==='either' && !i.before.indirect && dict[i.key]!==null);
        if (scalar) {
          const ref=refOf(ast.model.trailer.entries.Size+':0');
          assert.ok(!ast.objectNodes.has(label(ref)));
          extra.push({ref,value:dict[scalar.key]});
          dict[scalar.key]=ref;
          editDetail={mode:'promote',key:scalar.key,ref};
        } else if (collections && typed) {
          const key=items[0].key;
          if (['ArrayOfBeads','ArrayOfPages'].includes(schema)) {
            const ref=ast.model.catalog.entries.XXPeers.entries[schema==='ArrayOfBeads'?'Bead':'Plate'];
            assert.equal(dict.length,1);
            assert.ok(ref?.kind==='ref' && ast.model.resolve(ref)?.kind==='dict');
            dict.push(ref);
            editDetail={mode:'append',key:1,ref};
          } else if (['Extensions','ArrayOfDevExtensions'].includes(schema)) {
            const before=dict[key].entries.ExtensionLevel;
            assert.equal(before,1);
            dict[key]={kind:'dict',entries:{...dict[key].entries,ExtensionLevel:2}};
            editDetail={mode:'extension-level',key,before,after:2};
          } else {
            const from=dict[key];
            assert.equal(from.kind,'ref');
            const ref=refOf(ast.model.trailer.entries.Size+':0');
            assert.ok(!ast.objectNodes.has(label(ref)));
            const value=ast.model.resolve(from);
            extra.push({ref,value});
            dict[key]=ref;
            editDetail={mode:'redirect',key,from,ref};
          }
        } else if (collections) {
          // A dictionary bound to a page or article cannot be copied to
          // another object number without updating the owning tree. Exercise
          // an additional reference, leaving all existing bindings intact.
          const reference=items.find(i=>i.before.indirect);
          if (!reference) throw Error('collection needs a legal typed edit');
          const root=ast.model.trailer.entries.Root;
          const key='XXFieldProbe',ref=dict[reference.key];
          assert.ok(ref.kind==='ref' && !Object.hasOwn(ast.model.catalog.entries,key));
          editDetail={mode:'retain-ref',key,ref,slot:reference.key};
          const add=values=>{values[key]=ref};
          if (label(owner)===label(root)) return;
          extra.push({ref:root,value:edit(ast.model.catalog,[],add)});
        } else if (tuple && dict.length===1 && dict[0]?.kind==='ref') {
          const sibling={ArrayOfActionHideAnnots:13,ArrayOfAnnots:13,ArrayOfFonts:17,ArrayOfOCG:15,
            ArrayOfOCGindirect:15,ArrayOfOptContentGroups:15,ArrayOfOptContentOrderElements:15,
            ArrayOfOptContentOrders:15,ArrayOfPageTreeNodeKids:14,ArrayOfStreamsGeneral:18,ArrayOfStructElem:16,
            ArrayOfStructElemKids:16,ArrayOfStructElemParentTree:16,ArrayOf3DView:19,ArrayOfWebCapturePages:14,ArrayOfPages:14,
            ArrayOfWebCaptureImages:25,ArrayOfWebCaptureCommands:26,ArrayOfTrapNetVersionObjects:7}[items[0].target.schema];
          const ref=ast.model.catalog.entries.XXPeers.entries['Peer'+sibling];
          assert.ok(ref && dict[0].objectNumber!==ref.objectNumber,'needs second legal reference');
          assert.ok(ast.objectNodes.has(label(ref)));
          dict.push(ref);
          editDetail={mode:'append',key:1,ref};
        } else if (tuple && ['ArrayOfXRefWIntegers','ArrayOfXRefIndexIntegers'].includes(items[0].target.schema)) {
          editDetail={mode:'direct-number',key:1,from:dict[1],to:dict.length===3 ? 5 : 11};
          dict[1]=editDetail.to;
        } else if (!tuple && items[0].row.key==='*') {
          const first=items[0].key;
          const key={CharProcMap:'B',FontMap:'F2',XObjectMap:'Im2',RoleMap:'Heading',
            AppearanceSubDict:'Hover',DestsMap:'Section',ColorSpaceMap:'CS2',GraphicsStateParameterMap:'G2',
            DictionaryOfFunctions:'Ink2'}[items[0].target.schema];
          assert.ok(key && !Object.hasOwn(dict,key),'no legal sibling');
          dict[key]=dict[first];
          editDetail={mode:'alias',key,first};
        } else throw new Error('needs distinct typed alternative');
      });
      if (editDetail?.mode==='retain-ref' && !extra.length) entries(value)[editDetail.key]=editDetail.ref;
      const rules=items.map(x=>x.rule);
      const candidate=signed ? ast : apply(ast,{objects:[{ref:owner,value},...extra]},rules);
      if (!signed) assert.ok(candidate.revision>ast.revision);
      const output=disk(compile(candidate));
      if (signed) {
        assert.ok(protection);
        assert.equal(output.hash,sample.sha256);
        const copy=join(dir,'files',sample.sha256+'-preserved.pdf');
        writeFileSync(copy,output.saved);
        output.saved=readFileSync(copy);
        assert.deepEqual(output.saved,bytes);
      } else assert.notEqual(output.hash,sample.sha256);
      assert.ok(output.saved.subarray(0,bytes.length).equals(bytes));
      const reopened=parse(output.saved,{strictSyntax:true,strictFields:true,fieldRules:rules,strictPageTree:true,repairPageTree:false});
      assert.deepEqual(reopened.source.crossReferenceRepairs,[]);
      assert.deepEqual(reopened.pageTreeRepairs,[]);
      assert.deepEqual(validate(reopened,rules,true),[]);
      const savedNode=reopened.objectNodes.get(label(owner));
      const dict=path.reduce((v,k)=>entries(v)[k],savedNode.value);
      if (editDetail?.mode==='extension-level') {
        assert.equal(entries(dict)[editDetail.key].entries.ExtensionLevel,2);
      } else if (editDetail?.mode==='redirect') {
        assert.deepEqual(entries(dict)[editDetail.key],editDetail.ref);
        assert.deepEqual(describe(reopened.model.resolve(editDetail.ref)),describe(ast.model.resolve(editDetail.from)));
      } else if (editDetail?.mode==='promote') {
        assert.deepEqual(entries(dict)[editDetail.key],editDetail.ref);
        assert.deepEqual(reopened.model.resolve(editDetail.ref),extra[0].value);
      } else if (editDetail?.mode==='retain-ref') {
        assert.deepEqual(reopened.model.catalog.entries[editDetail.key],entries(dict)[editDetail.slot]);
        assert.deepEqual(reopened.model.catalog.entries[editDetail.key],editDetail.ref);
      } else if (editDetail?.mode==='append') {
        assert.deepEqual(entries(dict)[editDetail.key],editDetail.ref);
      } else if (editDetail?.mode==='direct-number') {
        assert.equal(entries(dict)[editDetail.key],editDetail.to);
      } else if (editDetail?.mode==='alias') {
        assert.deepEqual(entries(dict)[editDetail.key],entries(dict)[editDetail.first]);
      } else if (!signed) assert.deepEqual(entries(dict)[change],probe);
      const reached=new Map();
      const inspected=new Set();
      verify(reopened,sample,found=>{
        if (found.at.container!==label(owner).replace(' ',':')) return;
        const k=keyOf(found.schema,found.row.key);
        if (found.context.frame.value!==dict) return;
        inspected.add(found.key);
        if (!(typed||collections) || !reached.has(k)) reached.set(k,found);
      });
      if (group.dynamic && !collections && !signed) assert.ok(inspected.has(change),'unvalidated added sibling');
      if (typed) {
        for (const key of Object.keys(entries(dict))) assert.ok(inspected.has(key),'incomplete typed parent '+key);
      }
      for (const item of items) {
        const {target,rule,before,at,checks,choice,row}=item;
        try {
          const match=reached.get(keyOf(target.schema,target.key));
          assert.ok(match,'not reachable on reopen');
          assert.equal(match.at.path,at.path);
          assert.deepEqual(match.checks,checks);
          assert.ok(match.choices().some(c=>c.index===choice.index && c.match===choice.match && c.reference===choice.reference));
          if (choice.leaves) assert.deepEqual(match.choices().find(c=>c.index===choice.index).leaves,choice.leaves);
          const again=read(reopened,rule);
          const after={...describe(again.value),raw:describe(again.raw),type:again.type,indirect:again.indirect,
            origin:again.origin,version:again.version,source:origin(savedNode)};
          if (editDetail?.mode==='redirect' && editDetail.key===item.key) {
            assert.equal(after.indirect,true);
            assert.deepEqual(after.raw.value,editDetail.ref);
            assert.deepEqual({...after,source:null,raw:before.raw},{...before,source:null});
          } else if (editDetail?.mode==='extension-level' && editDetail.key===item.key) {
            assert.ok(!after.indirect && !before.indirect);
            const copy=structuredClone(again.value);
            assert.equal(copy.entries.ExtensionLevel,editDetail.after);
            copy.entries.ExtensionLevel=editDetail.before;
            assert.equal(describe(copy).sha256,before.sha256);
          } else if (editDetail?.mode==='direct-number' && editDetail.key===item.key) {
            assert.equal(again.value,editDetail.to);
            assert.equal(again.type,'integer');
          } else if (editDetail?.mode==='promote' && editDetail.key===item.key) {
            assert.equal(after.indirect,true);
            assert.deepEqual(after.raw.value,editDetail.ref);
            assert.deepEqual({...after,source:null,raw:before.raw,indirect:false},{...before,source:null});
          } else assert.deepEqual({...after,source:null},{...before,source:null});
          if (tuple && !rule.required) {
            item.omitFrom=({ArrayOfPaths:2,ArrayOf_3or4CalloutLineNumbers:4})[target.schema] ?? item.key;
            if (target.schema==='ArrayOf_4NumbersColorAnnotation' && item.key===2) item.omitFrom=1;
          }
          if (rule.required && row.defaultValue && !tuple && !['TRUE','FALSE'].includes(row.required))
            throw Error('conditional required default semantics');
          const dependency=dependencies?verifyDependency({ast,item,group,edit,entries,disk,parse,forge,apply,read,compile,label,describe}):undefined;
          const condition=rule.requiredForAnnotation ? checkConditional(item,group) : undefined;
          const inheritance=item.ancestor ? checkInheritance(item,group) : undefined;
          const omission=adverse(item,group,'omit');
          const incorrect=adverse(item,group,'wrong-type');
          let boundary;
          if(rule.streamLength) {
            const source=node.value.data,afterBytes=savedNode.value.data;
            assert.equal(source.length,again.value);
            assert.equal(sha(source),sha(afterBytes));
            boundary={...adverse(item,group,'stream-length'),length:source.length,data:sha(source)};
          }
          const treeControl=rule.tree?adverse(item,group,'tree'):undefined;
          const alt=rule.alternatives[0];
          const reference=(alt.indirect || rule.signatureMember || rule.indirectBefore && before.version<rule.indirectBefore) && alt.type!=='stream' ? adverse(item,group,'reference-form')
            : before.indirect ? adverse(item,group,'unresolved-reference') : undefined;
          const position=collections && (rule.countLike?'count':rule.memberLengths?'member-length':rule.forbiddenWhen?'mutually-exclusive':rule.bounds?'bounds':undefined);
          const relation=position?adverse(item,group,position):undefined;
          const enumeration=rule.standardSignatureFilter || alt.minItems || alt.itemCounts || alt.child || (alt.values?.length || alt.minimum!==undefined) && ['name','integer','number','string','string-ascii','string-text'].includes(alt.type)
            ? adverse(item,group,'value') : undefined;
          const signature=rule.signatureMember?checkSignature(item,group,reference):undefined;
          const versionControl=unavailable(item);
          const {witnesses,ruleResults,...definition}=row;
          const result={...target,file,sample:sample.sha256,definition,rule,at,checks,choice,before,
            mutation:{sibling:change,probe:group.dynamic && !signed?probe:undefined,typedEdit:editDetail,omitFrom:item.omitFrom,revision:candidate.revision},output:output.hash,after,omission,incorrect,reference,enumeration,relation,versionControl,inheritance,condition,protection,boundary,treeControl,signature,dependency};
          writeFileSync(join(dir,target.id+'.json'),JSON.stringify(result,null,2));
          passing.add(target.id);
        } catch(e) {problem(target,e)}
      }
    }
    function exercise() {
      if (!groups.size) return;
      const start=passing.size;
      let rejected;
      try {
        if (signed) {
          const plan=planPdfCompilation(ast,'full');
          assert.ok(plan.blockers.some(b=>b.code==='signature'));
          assert.throws(()=>createPdf2DocumentSession(sample.path,bytes),{code:'PDF_SIGNED_EDITING_BLOCKED'});
          assert.throws(()=>compile(ast,{mode:'full'}),{code:'signature'});
          assert.equal(ast.pendingObjects.size,0);
          protection={entries:signed,editor:'PDF_SIGNED_EDITING_BLOCKED',fullRewrite:'signature',
            untouched:ast.source.digest,blockers:plan.blockers};
        } else if (countPdfSignatures(ast.model)) throw Error('signed document');
        const reopened=parse(bytes,{strictSyntax:true,strictPageTree:true,repairPageTree:false});
        assert.equal(reopened.source.digest,ast.source.digest);
        assert.equal(disk(bytes).hash,sample.sha256);
      } catch(e) {rejected=e}
      for (const group of groups.values()) {
        const items=[...group.items.values()].filter(t=>!passing.has(t.target.id));
        if (!items.length) continue;
        try {
          if (rejected) throw rejected;
          exerciseGroup(group,items);
        } catch(e) {for (const item of items) problem(item.target,e)}
      }
      if (start!==passing.size) console.error(file,passing.size-start,'accepted, total',passing.size);
    }
    return {observe,exercise};
  }
  function finish() {
    const incomplete=targets.filter(x=>!passing.has(x.id)).map(x=>({...x,issues:pending.get(x.id) ?? []}));
    const result={priority,passed:[...passing].sort(),incomplete};
    writeFileSync(join(dir,'summary.json'),JSON.stringify(result,null,2));
    return result;
  }
  return {open,finish};
}

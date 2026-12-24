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
import { installed } from '../../document-check.mjs';
import { createHash } from 'node:crypto';
import { engine } from './runtime.mjs';
import { evaluateArlington, evaluateArlingtonOptions, unknown } from './arlington-predicates.mjs';
import { choose, chosenTypes, fieldDefinition, fieldResult, links, literal, matchDecodeFilter, record as collect, allowedLiterals, branchRule, requiresReference } from './arlington-fields.mjs';
import { extensionDeclarations, fontHasLatinChars, hexStringAt, pageStructureParent } from './arlington-observations.mjs';

const { isPdfRef, isPdfDict, isPdfStream, isPdfName } = await installed('document/dist/pdf/syntax/pdfValues.js');
const { extractPdfAcroFormFields } = await engine('document/pdfAcroformStructure');
const { extractPdfLogicalStructure } = await engine('document/pdfLogicalStructure');
const { extractPdfDestinationSnapshot } = await engine('document/pdfDestinationStructure');
const { inspectPdfLinearization } = await engine('document/pdfLinearization');
const { collectPdfNameTree } = await engine('document/pdfDocumentStructureHelpers');
const { collectPdfNumberTree } = await engine('document/pdfCatalogResources');
const { decodePdfTextString } = await installed('document/dist/pdf/syntax/pdfTextString.js');
const filtersWithDefaults=new Set(['ASCIIHexDecode','ASCII85Decode','LZWDecode','FlateDecode','RunLengthDecode',
  'CCITTFaxDecode','JBIG2Decode','DCTDecode','JPXDecode','Crypt','BrotliDecode']);

export function inspectTree({ definitions, unmatched, requiredAbsences }, tree, sample, sourceDocument = tree.model,
  { observe, containers, verifying = false } = {}) {
  const record = verifying ? () => {} : collect;
  const { model: document, source: { effectiveVersion: versionText } } = tree;
  const version=/^(?:1\.[0-7]|2\.0)$/u.test(versionText) ? Number(versionText) : undefined;
  sample.version=version;
  const resolveValue=value=>document.resolve(value);
  const eof=document.originalBytes.lastIndexOf('%%EOF');
  const headerOffset=document.header.span?.startOffset;
  const fileSize=eof>=0 && Number.isInteger(headerOffset) && eof>=headerOffset ? eof+5-headerOffset : undefined;
  const extensions=extensionDeclarations(tree);
  const hybridTrailers = new Set(document.xref.sections.flatMap(section=>{
    const entries=section.trailer?.entries;
    const checksum=literal(entries?.DocChecksum);
    const sidecars=document.resolve(entries?.AdditionalStreams);
    if (typeof checksum!=='string' || !/^[\da-f]{32}$/iu.test(checksum) || !Array.isArray(sidecars) ||
        sidecars.length===0 || sidecars.length%2!==0) return [];
    const offset=document.originalBytes.indexOf(Buffer.from('\ntrailer\n'),section.startOffset)+1;
    if (offset<=section.startOffset || createHash('md5').update(document.originalBytes.subarray(0,offset)).digest('hex')!==checksum.toLowerCase()) return [];
    return [section.trailer];
  }));
  const encryptionDictionary=document.resolve(document.trailer.entries.Encrypt);
  const trailerId=document.resolve(document.trailer.entries.ID);
  const verifiedAuthCode=document.security.integrity?.status==='validated'
    ? document.resolve(document.trailer.entries.AuthCode) : undefined;
  const trailerFrame={value:document.trailer,entries:document.trailer.entries,definition:definitions.get('FileTrailer')};
  const evaluation={resolve:resolveValue,version,extensions,trailerFrame,fileSize,encrypted:document.security.encrypted,
    locked:document.security.encrypted && document.security.decryption.status!=='authenticated'};
  const visited=new WeakMap();
  const seenTrees=new WeakSet();
  const fontRepertoire=new WeakMap();
  const pageStructures=new WeakMap();
  let parentTree;
  let logicalStructure;
  evaluation.fontHasLatinChars=frame=>{
    if (!fontRepertoire.has(frame.value)) fontRepertoire.set(frame.value,fontHasLatinChars(document,frame));
    return fontRepertoire.get(frame.value);
  };
  evaluation.localTargetAnnotation=(frame,value)=>{
    const action=frame.parent?.entries;
    if (evaluation.locked || literal(document.resolve(action?.S))!=='GoToE' || action.F!==undefined) return unknown;
    const entries=frame.entries;
    if (literal(document.resolve(entries.R))!=='C' || entries.N!==undefined) return false;
    const authoredPage=document.resolve(entries.P);
    const named=typeof authoredPage==='string' ? extractPdfDestinationSnapshot(document,authoredPage) : undefined;
    try {
      const pages=tree.pages;
      const index=Number.isSafeInteger(authoredPage) ? authoredPage : named?.pageNumber-1;
      if (!Number.isSafeInteger(index) || index<0 || index>=pages.length) return false;
      const annots=document.resolve(pages[index].dict.entries.Annots);
      if (!Array.isArray(annots)) return false;
      const candidates=Number.isSafeInteger(value) ? [annots[value]] : annots.filter(item=>{
        const annotation=document.resolve(item);
        return isPdfDict(annotation) && document.resolve(annotation.entries.NM)===value;
      });
      const attachment=candidates.length===1 ? document.resolve(candidates[0]) : undefined;
      return isPdfDict(attachment) && literal(document.resolve(attachment.entries.Subtype))==='FileAttachment'
        && attachment.entries.FS!==undefined;
    } catch { return unknown; }
  };
  function structureParent(frame) {
    if (evaluation.locked) return {required:unknown};
    if (!pageStructures.has(frame.value)) {
      let result={required:unknown};
      try {
        const page=tree.pages.find(candidate=>candidate.dict===frame.value);
        if (page) result=pageStructureParent(tree,page,reference=>parentTree ??= collectPdfNumberTree(document,reference),
          ()=>logicalStructure ??= extractPdfLogicalStructure(document));
      } catch { /* Unreadable page contents cannot establish a structural witness. */ }
      pageStructures.set(frame.value,result);
    }
    return pageStructures.get(frame.value);
  }
  evaluation.pageContainsStructContentItems=frame=>structureParent(frame).required;
  evaluation.imageIsStructContentItem=(frame,key)=>{
    if (!isPdfStream(frame.value) || !isPdfRef(frame.raw)) return unknown;
    if (document.catalog.entries.StructTreeRoot===undefined) return false;
    logicalStructure ??= extractPdfLogicalStructure(document);
    if (!logicalStructure) return unknown;
    const image=refText(frame.raw);
    const owners=logicalStructure.elements.filter(element=>element.kids.some(kid=>kid.kind==='object' && kid.ref===image));
    if (!owners.length) return logicalStructure.unlinkedElements ? unknown : false;
    if (key===undefined) return true;
    const mapping=logicalStructure.parentTree?.entries.find(entry=>entry.key===key);
    return mapping && owners.length===1 && mapping.elementRefs.includes(owners[0].ref) ? true : unknown;
  };
  const refText=raw=>isPdfRef(raw) ? `${raw.objectNumber}:${raw.generationNumber}` : undefined;
  const evidence=(path,raw)=>({sample:sample.path,path,...(refText(raw) ? {object:refText(raw)} : {})});
  function containingRef(frame) {
    for (;frame;frame=frame.parent) {
      const ref=refText(frame.raw);
      if (ref) return ref;
    }
  }
  const formTypes=new Map();
  if (!evaluation.locked && document.catalog.entries.AcroForm!==undefined) {
    try {
      for (const field of extractPdfAcroFormFields(document)) if (field.ref) formTypes.set(field.ref,fieldDefinition(field));
    } catch (error) { sample.formIndexIssue=error instanceof Error ? error.message : String(error) }
  }

  function semanticTree(raw,candidates,treeType,path,depth,parent) {
    const value=document.resolve(raw);
    if (!isPdfDict(value) || seenTrees.has(value) || depth>120) return;
    seenTrees.add(value);
    const pairKey=treeType==='name-tree' ? 'Names' : 'Nums';
    const items=document.resolve(value.entries[pairKey]);
    const frame={value,raw,entries:value.entries,parent};
    if (Array.isArray(items)) for (let index=1;index<items.length;index+=2) walk(items[index],candidates,`${path}/${pairKey}[${index}]`,depth+1,[],frame);
    const children=document.resolve(value.entries.Kids);
    if (Array.isArray(children)) children.forEach((entry,index)=>semanticTree(entry,candidates,treeType,`${path}/Kids[${index}]`,depth+1,frame));
  }

  function walk(raw,candidates,path,depth=0,streamFilters=[],parent) {
    const value=document.resolve(raw);
    if (depth>120 || !(Array.isArray(value) || isPdfDict(value) || isPdfStream(value)) || !candidates.length) return;
    const observedForm=formTypes.get(refText(raw));
    const chosen=(observedForm && candidates.find(candidate=>candidate.name===observedForm)) || choose(candidates,value,document);
    if (!chosen) {
      const key=candidates.map(item=>item.name).sort().join('|');
      record(unmatched,key,evidence(path,raw));
      return;
    }
    const history=visited.get(value) ?? new Set();
    if (history.has(chosen.name)) return;
    history.add(chosen.name);
    visited.set(value,history);
    record(chosen.witnesses,JSON.stringify([sample.path,path]),{...evidence(path,raw),version});
    const entries=isPdfStream(value) ? value.dict.entries : isPdfDict(value) ? value.entries : value;
    const frame={value,raw,entries,parent,definition:chosen};
    const exact=new Map(chosen.rows.map(row=>[row.key,row]));
    const repeat=chosen.rows.filter(row=>/^\d+\*$/u.test(row.key));
    const repeatStart=Number(repeat[0]?.key.slice(0,-1));
    for (const row of chosen.rows) {
      const actual=document.resolve(entries[row.key]);
      const legalArrayNull=Array.isArray(value) && actual===null && chosenTypes(row,null).length>0;
      if (row.key.includes('*') || row.inherited!=='FALSE'
        || Object.hasOwn(entries,row.key) && (actual!==null || legalArrayNull)) continue;
      const absent={...evaluation,frame,value:undefined};
      if (evaluateArlington(row.since,{...absent,mode:'since'})!==true) continue;
      const required=evaluateArlington(row.required,absent);
      if (required===true) record(requiredAbsences,JSON.stringify([chosen.name,row.key,sample.path,path]),{schema:chosen.name,key:row.key,required:row.required,
        ...evidence(path,raw),version});
    }
    for (const [key,child] of Object.entries(entries)) {
      const relativeIndex=Number(key)-repeatStart;
      const repeated=Array.isArray(value) && relativeIndex>=0 ? repeat[relativeIndex%repeat.length] : undefined;
      const row=exact.get(key) ?? repeated ?? exact.get('*');
      if (!row) continue;
      const childPath=Array.isArray(value) ? `${path}[${key}]` : `${path}/${key}`;
      const resolved=document.resolve(child);
      const knownUnencrypted=value===encryptionDictionary || value===trailerId || value===verifiedAuthCode && key==='MAC';
      const context={...evaluation,frame,value:resolved,entryKey:key,repeatKey:repeated===row ? row.key : undefined,wildcardEntry:row.key==='*',knownUnencrypted,decodeText:decodePdfTextString,
        isHexString:()=>hexStringAt(document,frame,key,child)};
      if (chosen.name==='PageObject' && key==='StructParents') context.danglingPageStructureParent=structureParent(frame).dangling;
      const quartzUse=chosen.name==='GraphicsStateParameter' && ['AAPL:ST','AAPL:AA'].includes(key)
        || chosen.name==='AAPL_ST' && parent?.definition?.name==='GraphicsStateParameter'
        || chosen.name==='DocInfo' && key==='AAPL:Keywords';
      if (quartzUse) context.extensions=new Map(extensions).set('AAPL',true);
      if (chosen.name==='FileTrailer' && (hybridTrailers.has(value) ||
          value===document.trailer && hybridTrailers.has(document.xref.sections[0]?.trailer))) {
        context.extensions=new Map(extensions).set('OpenOffice',true);
      }
      const dssKey=chosen.name==='VRI' ? {Cert:'Certs',CRL:'CRLs',OCSP:'OCSPs'}[key] : undefined;
      if (dssKey && Array.isArray(resolved)) {
        const dss=document.resolve(document.catalog.entries.DSS);
        const publicEvidence=isPdfDict(dss) && document.resolve(dss.entries[dssKey]);
        const references=new Set(Array.isArray(publicEvidence) ? publicEvidence.filter(item=>isPdfRef(item)
          && isPdfStream(document.resolve(item))).map(refText) : []);
        context.vriMaterialMatch=resolved.length>0 && resolved.every(item=>isPdfRef(item) && references.has(refText(item)));
      }
      const filterParameters=key==='Filter' ? 'DecodeParms' : key==='FFilter' ? 'FDecodeParms' : undefined;
      if (filterParameters && isPdfStream(value) && Array.isArray(resolved) && resolved.length
        && document.resolve(entries[filterParameters])==null
        && resolved.every(item=>filtersWithDefaults.has(literal(document.resolve(item))))) {
        // ISO 32000, Table 5 permits omission when each filter uses its default parameters.
        context.defaultDecodeParameters={key:filterParameters,count:resolved.length};
      }
      const parameterFilter=key==='DecodeParms' ? 'Filter' : key==='FDecodeParms' ? 'FFilter' : undefined;
      const localFilters=parameterFilter ? document.resolve(entries[parameterFilter]) : undefined;
      const filters = Array.isArray(localFilters) ? localFilters.map(filter=>literal(document.resolve(filter)))
        : localFilters ? [literal(localFilters)] : [];
      function linkedDefinitions(index) {
        const namedFilter = parameterFilter && !Array.isArray(resolved) ? filters[0]
          : Array.isArray(value) ? streamFilters[Number(key)] : undefined;
        const linked=matchDecodeFilter(links(definitions,row,index),namedFilter,version);
        const customPrefix=parent?.definition?.name==='IndependentContainer' && parent.entries.XXPrefix;
        if (chosen.name==='ArrayOfDevExtensions' && (parent?.definition?.name==='Extensions' || customPrefix)) {
          const prefix=customPrefix ? literal(customPrefix) : path.split('/').at(-1);
          const schema=prefix==='ISO_' ? 'ISO_DevExtensions' : prefix==='GTSm' ? 'GTSm_DevExtensions' : 'DevExtensions';
          return linked.filter(candidate=>candidate.name===schema);
        }
        return linked;
      }
      const {result,checks}=fieldResult(row,child,resolved,context,(index,kind,rule)=>{
        const linked=linkedDefinitions(index);
        const checkValue=value=>{
          const observedLinkedForm=formTypes.get(refText(value));
          const type=(observedLinkedForm && linked.find(candidate=>candidate.name===observedLinkedForm)
            || choose(linked,document.resolve(value),document))?.name;
          return type ? evaluateArlingtonOptions(rule,{...context,value:type}) : unknown;
        };
        if (kind!=='name-tree' && kind!=='number-tree') return checkValue(child);
        const tree=kind==='name-tree' ? collectPdfNameTree(document,child) : collectPdfNumberTree(document,child);
        const results=tree.entries.map(item=>checkValue(item.value));
        if (results.includes(false)) return false;
        if (!tree.nodes.length || results.includes(unknown)) return unknown;
        return true;
      });
      const owner=containingRef(frame);
      const at={...evidence(childPath,child),...(owner ? {container:owner} : {}),version,
        ...(context.danglingPageStructureParent ? {dangling:context.danglingPageStructureParent} : {})};
      if (observe && result==='basic-checks-pass') observe({
        schema:chosen.name,row,at,key,child,resolved,context,checks,
        choices:()=>chosenTypes(row,resolved).map(({index,kind,branch})=>{
          const linked=linkedDefinitions(index);
          const tree=(kind==='name-tree'?collectPdfNameTree(document,child,true)
            :kind==='number-tree'?collectPdfNumberTree(document,child):undefined);
          const leaves=tree?.entries.map(e=>({
            key:e.name??e.key,source:e.sourceNodeRef,ref:refText(e.value),type:choose(linked,document.resolve(e.value),document)?.name,
          }));
          const match=tree ? !tree.diagnostics?.length && leaves.length && leaves.every(e=>e.type)
            ? [...new Set(leaves.map(e=>e.type))].sort().join('|'):undefined
            : linked.length ? choose(linked,resolved,document)?.name : undefined;
          return {kind,index,branch,...(tree?{leaves}:{}),reference:requiresReference(branchRule(row.indirect,index),context),
            values:allowedLiterals(branchRule(row.values,index)),link:branchRule(row.link,index),
            linked:linked.map(item=>item.name),match};
        }),
      });
      record(row.witnesses,JSON.stringify([result,sample.path,childPath,at.object]),{result,...at});
      for (const item of checks) {
        if (item.column==='type' && !item.expression.includes('fn:') || !item.expression) continue;
        record(row.ruleResults,JSON.stringify([item.column,item.expression,item.result,sample.path,childPath,at.object]),{...item,...at});
      }
      for (const {index,kind} of chosenTypes(row,resolved)) {
        const linked=linkedDefinitions(index);
        if (kind==='name-tree' || kind==='number-tree') semanticTree(child,linked,kind,childPath,depth+1,frame);
        else walk(child,linked,childPath,depth+1,filters,frame);
      }
    }
  }

  // Keep checksum-bearing producer entries attached to their physical revision
  // on both the original and the incrementally saved document.
  for (const section of document.xref.sections) {
    if (hybridTrailers.has(section.trailer)) {
      walk(section.trailer,[definitions.get('FileTrailer')],`file/xref-history[${section.startOffset}]/trailer`);
    }
  }
  walk(document.trailer,[definitions.get('FileTrailer')],'trailer');
  // Only a locally supplied manifest can designate independent test
  // containers. An untrusted file cannot assign itself a type.
  const typed=containers?.[sample.sha256];
  if (typed) {
    const records=document.catalog.entries.XXContainers;
    if (!Array.isArray(records) || records.length!==typed.cases.length || Number(typed.version)!==version)
      throw new Error('Container inventory mismatch');
    records.forEach((raw,index)=>{
      const value=document.resolve(raw);
      const key=typed.cases[index];
      if (!isPdfRef(raw) || !isPdfDict(value) || literal(value.entries.XXSchema)!==key || !definitions.has(key))
        throw new Error('Invalid container '+key);
      const frame={raw,value,entries:value.entries,definition:{name:'IndependentContainer'}};
      const filters=key==='ArrayOfDecodeParams' && Array.isArray(value.entries.Filter)?value.entries.Filter.map(literal):[];
      walk(value.entries.XXValue,[definitions.get(key)],'trailer/Root/XXContainers['+index+']/XXValue',0,filters,frame);
    });
  }
  if (sourceDocument!==document) {
    // Opening an authenticated document consumes the Crypt filter. Check its authored parameters on the same reached stream.
    for (const [key,{value}] of sourceDocument.objects) {
      const decoded=document.objects.get(key)?.value;
      if (!isPdfStream(value) || !decoded || !visited.has(decoded)) continue;
      const filter=sourceDocument.resolve(value.dict.entries.Filter);
      const first=Array.isArray(filter) ? sourceDocument.resolve(filter[0]) : filter;
      if (literal(first)!=='Crypt') continue;
      const params=sourceDocument.resolve(value.dict.entries.DecodeParms);
      const parameter=Array.isArray(params) ? params[0] : value.dict.entries.DecodeParms;
      if (!isPdfDict(sourceDocument.resolve(parameter))) continue;
      walk(parameter,[definitions.get('FilterCrypt')],`Stream[${key.replace(' ',':')}]/DecodeParms${Array.isArray(params) ? '[0]' : ''}`);
    }
  }
  const linearization=inspectPdfLinearization(document);
  if (linearization?.parameterRef) {
    const [objectNumber,generationNumber]=linearization.parameterRef.split(':').map(Number);
    sample.linearizationStatus=linearization.status;
    walk({kind:'ref',objectNumber,generationNumber},[definitions.get('LinearizationParameterDict')],'file/linearization-parameters');
  }
  for (const {value,objectNumber,generationNumber} of document.objects.values()) {
    const type=isPdfStream(value) && value.dict.entries.Type;
    if (!isPdfName(type) || !['XRef','ObjStm'].includes(type.value)) continue;
    const className=type.value==='XRef' ? 'XRefStream' : 'ObjectStream';
    walk({kind:'ref',objectNumber,generationNumber},[definitions.get(className)],className);
  }
}

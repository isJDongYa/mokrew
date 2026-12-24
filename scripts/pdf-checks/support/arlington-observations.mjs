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
import { engine } from './runtime.mjs';
import { unknown } from './arlington-predicates.mjs';
import { literal } from './arlington-fields.mjs';
const { readPdfPageContentMember } = await engine('document/pdfDocumentAst');
const { isPdfRef, isPdfDict, isPdfStream, isPdfName } = await installed('document/dist/pdf/syntax/pdfValues.js');
const { extractPdfMetadata } = await engine('document/pdfMetadataStructure');
const { cffFontForDefinition,cidToGidMapForDefinition,trueTypeFontForDefinition,type1FontForDefinition } = await engine('font/pdfEmbeddedFonts');
const { parsePdfToUnicodeCMap } = await engine('font/pdfToUnicodeCmap');

export function extensionDeclarations({ model: document, source: { extensions: declarations } }) {
  const observed=(prefix,baseVersion,level)=>declarations.some(entry=>
    entry.prefix===prefix && entry.baseVersion===baseVersion && entry.level===level && entry.versionMatches && entry.revisionMatches);
  const metadata=extractPdfMetadata(document);
  const profile=metadata.declarations;
  const extensions=new Map();
  const add=(name,declared)=>{ if (declared) extensions.set(name,true) };
  extensions.set('ADBE_Extn3',[3,5,8].some(level=>observed('ADBE','1.7',level)));
  extensions.set('ADBE_Extn5',[5,8].some(level=>observed('ADBE','1.7',level)));
  extensions.set('ETSI_PAdES',observed('ESIC','1.7',1) || observed('ESIC','1.7',2) || observed('ADBE','1.7',8));
  add('ISO_19005_3',profile.some(item=>item.family==='PDF/A' && /^PDF\/A-3[abu]?$/iu.test(item.label)));
  add('PDF_X',profile.some(item=>item.family==='PDF/X'));
  add('WTPDF',profile.some(item=>item.family==='WTPDF' || item.family==='PDF/UA' && item.part===2));
  add('EAPDF_1',profile.some(item=>item.family==='EA-PDF' && item.part===1) &&
    profile.some(item=>item.family==='PDF/A' && /^PDF\/A-(?:3[au]|4[fe]?)$/iu.test(item.label)));
  // The pinned alias covers the ISO 16612 profiles that require a DPart node-name list.
  const pdfVt=profile.some(item=>item.family==='PDF/VT' && /^PDF\/VT-(?:1|2s?|3)$/iu.test(item.label));
  if (pdfVt || document.catalog.entries.Metadata===undefined || metadata.metadata?.declarations) extensions.set('PDF_VT2',pdfVt);
  // ISO 21812-1:2019 clause 5 identifies print product metadata by its GTSm developer extension.
  add('ISO_21812',declarations.some(entry=>entry.prefix==='GTSm' && entry.baseVersion==='1.7'
    && entry.level===1 && entry.versionMatches));
  const layers=document.resolve(document.catalog.entries.OCProperties);
  const groups=document.resolve(isPdfDict(layers) ? layers.entries.OCGs : undefined);
  const processingGroups=new Set(['Structural','Dimensions','Braille','Legend','Positions','White','Varnish','Primer','PlateMaking']);
  add('ISO_19593',Array.isArray(groups) && groups.some(raw=>{
    const group=document.resolve(raw);
    if (!isPdfDict(group) || literal(document.resolve(group.entries.Type))!=='OCG') return false;
    const metadata=document.resolve(group.entries.GTS_Metadata);
    return isPdfDict(metadata) && processingGroups.has(literal(document.resolve(metadata.entries.GTS_ProcStepsGroup)));
  }));
  for (const level of [24064,32001,32002,32003,32004,32007]) extensions.set('ISO_TS_'+level,observed('ISO_','2.0',level));
  return extensions;
}

export function hexStringAt(document,frame,key,raw) {
  function lexicalSource(ref) {
    if (!isPdfRef(ref)) return;
    try { return document.inspectObjectSyntax(ref.objectNumber+' '+ref.generationNumber); }
    catch { return undefined; }
  }
  const indirect=lexicalSource(raw);
  if (indirect) {
    const token=indirect.tokens[0];
    return token?.kind==='hex-string' ? true : token?.kind==='literal-string' ? false : unknown;
  }
  const source=lexicalSource(frame.raw);
  if (!source || source.space!=='file' || source.tokens[0]?.kind!=='dict') return unknown;
  const direct=[];
  let end=-1;
  for (const token of source.tokens.slice(1)) {
    if (token.span.startOffset<end) continue;
    direct.push(token);
    end=token.span.endOffset;
  }
  for (let index=0;index+1<direct.length;index+=2) {
    const name=direct[index];
    if (name.kind!=='name' || document.originalBytes.toString('latin1',name.span.startOffset,name.span.endOffset)!=='/'+key) continue;
    const value=direct[index+1];
    if (value.kind==='hex-string') return true;
    if (value.kind==='literal-string') return false;
  }
  return unknown;
}

function mappedLatinOutline(document,stream,codeBytes,font,glyphAtCode) {
  if (!isPdfStream(stream)) return false;
  const map=parsePdfToUnicodeCMap(stream,document.objects);
  // In this proof path, inspect one unambiguous codespace and its native character width.
  if (map?.spaces.length!==1 || map.spaces[0].bytes!==codeBytes) return false;
  const {min,max}=map.spaces[0];
  for (let code=min;code<=max;code++) {
    const text=map.get(code.toString(16).padStart(codeBytes*2,'0').toUpperCase());
    if (typeof text!=='string' || !text.length
      || ![...text].every(character=>/\p{Letter}/u.test(character) && /\p{Script=Latin}/u.test(character))) continue;
    const glyph=glyphAtCode(code);
    if (Number.isInteger(glyph) && glyph>0 && font.glyphPath(glyph)?.some(command=>
      ['lineTo','quadraticCurveTo','bezierCurveTo'].includes(command.type))) return true;
  }
  return false;
}

export function fontHasLatinChars(document,frame) {
  if (literal(document.resolve(frame.entries.Type))!=='FontDescriptor') return unknown;
  const font={kind:'dict',entries:{FontDescriptor:frame.raw}};
  const latin='ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyzÀÉÑÜßāčğœƵ';
  try {
    const parent=frame.parent?.entries;
    const subtype=literal(document.resolve(parent?.Subtype));
    const baseFont=literal(document.resolve(parent?.BaseFont));
    if (subtype==='Type1' && !['FontFile','FontFile2','FontFile3'].some(key=>frame.entries[key]!==undefined)
      && /^(?:Times-(?:Roman|Bold|Italic|BoldItalic)|(?:Helvetica|Courier)(?:-Bold|-Oblique|-BoldOblique)?)$/u.test(baseFont)) return true;
    if (subtype==='Type3') {
      const characters=document.resolve(parent.CharProcs);
      const encoding=document.resolve(parent.Encoding);
      const differences=isPdfDict(encoding) ? document.resolve(encoding.entries.Differences) : undefined;
      if (isPdfDict(characters) && Array.isArray(differences) && differences.some(item=>{
        const glyph=literal(document.resolve(item));
        return typeof glyph==='string' && /^[A-Za-z]$/u.test(glyph)
          && isPdfStream(document.resolve(characters.entries[glyph]));
      })) return true;
    }
    const trueType=trueTypeFontForDefinition(document.objects,font);
    if (trueType && [...latin].some(character=>trueType.glyphIndexForCodePoint(character.codePointAt(0))>0)) return true;
    const cff=cffFontForDefinition(document.objects,font);
    const named=cff ?? type1FontForDefinition(document.objects,font);
    if (named && [...latin.slice(0,52)].some(character=>named.glyphIndexForGlyphName(character)>0)) return true;
    const composite=frame.parent?.parent?.parent?.entries;
    const encoding=literal(document.resolve(composite?.Encoding));
    const toUnicode=document.resolve(composite?.ToUnicode);
    const ownerAnchored=document.resolve(parent?.FontDescriptor)===frame.value;
    if (trueType && ownerAnchored && subtype==='TrueType') {
      const flags=document.resolve(frame.entries.Flags);
      const implicitEncoding=document.resolve(parent.Encoding)===undefined || Number.isInteger(flags) && (flags & 4)!==0;
      if (implicitEncoding && mappedLatinOutline(document,document.resolve(parent.ToUnicode),1,trueType,
        code=>trueType.glyphIndexForEncodedCode(code))) return true;
    }
    const descendants=document.resolve(composite?.DescendantFonts);
    if (trueType && ownerAnchored && subtype==='CIDFontType2' && parent.CIDToGIDMap!==undefined
      && ['Identity-H','Identity-V'].includes(encoding) && Array.isArray(descendants) && descendants.length===1
      && document.resolve(descendants[0])===frame.parent.value) {
      const cidToGid=cidToGidMapForDefinition(document.objects,frame.parent.value);
      if (cidToGid && mappedLatinOutline(document,toUnicode,2,trueType,code=>cidToGid==='identity' ? code : cidToGid.get(code))) return true;
    }
    if (cff && ['Identity-H','Identity-V'].includes(encoding) && isPdfStream(toUnicode)) {
      const mappings=parsePdfToUnicodeCMap(toUnicode,document.objects);
      if (mappings) for (let code=0;code<=0xffff;code++) {
        const text=mappings.get(code.toString(16).padStart(4,'0').toUpperCase());
        if (typeof text!=='string' || !/\p{Script=Latin}/u.test(text)) continue;
        const glyph=cff.glyphIndexForCid(code);
        if (glyph>0 && cff.glyphPath(glyph)) return true;
      }
    }
  } catch { /* An unreadable font does not establish its repertoire. */ }
  return unknown;
}

function pageOwnedMarkedContent(tree,page) {
  const document = tree.model;
  const resolve=value=>document.resolve(value);
  const raw=resolve(page.dict.entries.Contents);
  if (raw==null && page.dict.entries.Contents!=null) return;
  const streams=Array.isArray(raw) ? raw : raw==null ? [] : [page.dict.entries.Contents];
  const properties=document.resolve(page.resources?.entries.Properties);
  const marked=new Map(), markedStack=[];
  const incomplete=()=>({marked,complete:false});
  function remember({mcid,contentRef}) {
    if (mcid===undefined) return;
    const locations=marked.get(mcid) ?? [];
    locations.push(contentRef);
    marked.set(mcid,locations);
  }
  for (const [index, streamRef] of streams.entries()) {
    const source=resolve(streamRef);
    if (!isPdfStream(source)) return incomplete();
    let ast;
    try { ast=readPdfPageContentMember(tree, page.pageNumber, index); }
    catch { return incomplete(); }
    if (!ast || ast.opaque) return incomplete();
    const contentRef=isPdfRef(streamRef) ? `${streamRef.objectNumber}:${streamRef.generationNumber}` : undefined;
    for (const node of ast.nodes) {
      if (!['BDC','BMC','DP','EMC'].includes(node.operator)) continue;
      if (node.operandError) return incomplete();
      if (node.operator==='EMC') {
        const entry=markedStack.pop();
        if (!entry) return incomplete();
        remember(entry);
        continue;
      }
      const [tag,property]=node.operands;
      const artifact=literal(tag)==='Artifact' || markedStack.at(-1)?.artifact===true;
      let mcid;
      if (!artifact && node.operator!=='BMC') {
        const settings=isPdfName(property) ? resolve(properties?.entries?.[property.value]) : property;
        if (!isPdfDict(settings)) return incomplete();
        if (Object.hasOwn(settings.entries,'MCID')) {
          mcid=resolve(settings.entries.MCID);
          if (!Number.isSafeInteger(mcid) || mcid<0) return incomplete();
        }
      }
      const claim={artifact,mcid,contentRef};
      if (node.operator==='DP') remember(claim);
      else markedStack.push(claim);
    }
    if (ast.trailingOperandCount) return incomplete();
  }
  return {marked,complete:markedStack.length===0};
}

export function pageStructureParent(tree,page,getParentTree,getLogicalStructure) {
  const document = tree.model;
  const root=document.resolve(document.catalog.entries.StructTreeRoot);
  const key=document.resolve(page.dict.entries.StructParents);
  if (root===undefined && !Object.hasOwn(document.catalog.entries,'StructTreeRoot')) {
    return {required:false,...(Number.isSafeInteger(key) && key>=0 ? {dangling:{key,registeredSlots:0}} : {})};
  }
  if (!isPdfDict(root) || !isPdfRef(page.pageRef)) return {required:unknown};
  const owned=pageOwnedMarkedContent(tree,page);
  if (!owned) return {required:unknown};
  const pageRef=`${page.pageRef.objectNumber}:${page.pageRef.generationNumber}`;
  const elements=getLogicalStructure()?.elements ?? [];
  const candidates=elements.flatMap(element=>!element.ref || element.mismatchedParent ? [] : element.kids.flatMap(kid=>{
    const locations=owned.marked.get(kid.mcid);
    return kid.pageRef===pageRef && locations?.length===1 && (!kid.streamRef || kid.streamRef===locations[0])
      ? [{owner:element.ref,mcid:kid.mcid}] : [];
  }));
  if (!Object.hasOwn(page.dict.entries,'StructParents')) {
    return {required:candidates.length ? true : !owned.complete || owned.marked.size ? unknown : false};
  }
  if (!Number.isSafeInteger(key) || key<0) return {required:unknown};
  const matches=getParentTree(root.entries.ParentTree).entries.filter(item=>item.key===key);
  if (matches.length!==1) return {required:unknown};
  const links=document.resolve(matches[0].value);
  if (!Array.isArray(links)) return {required:unknown};
  if (candidates.some(({owner,mcid})=>{
    const ref=links[mcid];
    return isPdfRef(ref) && `${ref.objectNumber}:${ref.generationNumber}`===owner;
  })) return {required:true};
  if (!owned.complete || owned.marked.size) return {required:unknown};
  const registeredSlots=links.filter(link=>link!==null).length;
  return {required:false,dangling:{key,registeredSlots,physicalMarkedContent:0}};
}

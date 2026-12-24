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

import { objectKey } from '@mokrew/document/pdf/syntax/pdfValues';
import type { createPdfDocumentAst } from './pdfDocumentAst.js';

type Ast = ReturnType<typeof createPdfDocumentAst>;
type Reference = { objectNumber:number; generationNumber:number };
type Issue = { code:string; ref?:Reference; ownerRef?:Reference; path?:readonly string[] };
type Signal = Pick<AbortSignal,'throwIfAborted'>;
const refKey=(ref:Reference)=>objectKey(ref.objectNumber,ref.generationNumber);

// Keep structural keys and array indices. Names under resource dictionaries
// and arbitrary extension keys are document data, not diagnostic labels.
const structuralKeys=new Set([
  'Root','Info','Pages','Kids','Parent','Contents','Resources','Font','XObject','Annots','AP','AS','N','D','R',
  'Popup','IRT','P','MediaBox','CropBox','Rotate','A','AA','Dest','Dests','Names','Next','Prev','First','Last',
  'Outlines','AcroForm','Fields','DR','OCProperties','ExtGState','Pattern','Shading','ColorSpace','Properties',
  'Metadata','Length','Filter','DecodeParms','ToUnicode','FontDescriptor','FontFile','FontFile2','FontFile3',
  'DescendantFonts','Encoding','Widths','Mask','SMask','StructTreeRoot','ParentTree','PageLabels','EmbeddedFiles',
]);
const structuralPath=(path:readonly string[])=>
  path.map(key=>structuralKeys.has(key) || /^(?:0|[1-9]\d{0,8})$/u.test(key) ? key : '[name]');

// Follow inbound references until a page or a trailer entry is reached. A
// Page is a boundary: following its incoming Kids edge would falsely report
// every sibling when just one page has a broken Contents entry.
export function publicPdfDiagnostics(ast:Ast, issues:readonly Issue[], signal?:Signal) {
  if (!issues.some(issue=>issue.code==='pdf-reference.unresolved')) return issues;
  const pageIndex=new Map<string,number>();
  const inherited=new Map<string,number[]>();
  for (const [index,page] of ast.pages.entries()) {
    signal?.throwIfAborted();
    if (page.pageRef) pageIndex.set(refKey(page.pageRef),index+1);
    const source=page.inheritance?.attributes?.Resources;
    if (source?.inherited && source.objectRef) {
      const key=refKey(source.objectRef);
      let entries=inherited.get(key);
      if (!entries) inherited.set(key,entries=[]);
      entries.push(index+1);
    }
  }
  function impact(owner:Reference|undefined,field:string|undefined) {
    if (!owner) return {scope:'document'};
    const queue=new Map([[refKey(owner),field]]);
    const pages=new Set<number>();
    let global=false;
    for (const [key,part] of queue) {
      signal?.throwIfAborted();
      const page=pageIndex.get(key);
      if (page) { pages.add(page); continue; }
      if (part==='Resources' && inherited.has(key)) {
        for (const number of inherited.get(key) ?? []) pages.add(number);
        continue;
      }
      for (const {fromKey,path} of ast.model.objectReferences.incoming.get(key)??[]) {
        if (fromKey===null) global=true;
        else if (!queue.has(fromKey)) queue.set(fromKey,path[0]);
      }
    }
    if (!pages.size) return {scope:global?'document':'detached'};
    const numbers=[...pages].sort((a,b)=>a-b);
    return {scope:global?'document':'pages',pages:numbers.slice(0,100),pageCount:numbers.length};
  }
  return issues.map(issue=>{
    if (issue.code!=='pdf-reference.unresolved') return issue;
    const path=issue.path??[];
    return {...issue,path:structuralPath(path),impact:impact(issue.ownerRef,path[0])};
  });
}

type StreamIssue = {code:string;severity:string;message:string;sourceSpan?:{start:number;end:number}};
type Stream = {sourceLength:number;opaque:boolean;diagnostics:readonly StreamIssue[]};

// Source offsets are half-open. A filter failure has no decoded address;
// a syntax error in decoded instructions must not be reported as a file offset.
export function publicContentDiagnostics(stream:Stream) {
  const diagnostics=stream.diagnostics.slice(0,20).map(issue=>{
    if (issue.code!=='pdf-content.decode' && issue.code!=='pdf-content.syntax') return issue;
    // A bounded filter identifier is part of the stream dictionary.
    // Do not forward arbitrary decoder messages or encoded payloads.
    if (issue.code==='pdf-content.decode' &&
      /^Unsupported PDF stream filters: [A-Za-z][A-Za-z0-9_.-]{0,63}(?:, [A-Za-z][A-Za-z0-9_.-]{0,63}){0,7}$/u.test(issue.message))
      return issue;
    return {code:issue.code,severity:issue.severity,sourceSpan:issue.sourceSpan,
      message:issue.code==='pdf-content.decode'?'无法解码该内容流。':'无法完整解析该内容流。'};
  });
  if (!stream.opaque) return {diagnostics};
  const error=stream.diagnostics.find(issue=>issue.code==='pdf-content.incomplete-inline-image')
    ??stream.diagnostics[0];
  const start=error?.code==='pdf-content.incomplete-inline-image' ? error.sourceSpan?.start??0 : 0;
  return {diagnostics,uninterpreted:{space:error?.code==='pdf-content.decode'?'encoded':'decoded',
    start,end:stream.sourceLength,code:error?.code,...(error?.sourceSpan?{errorAt:error.sourceSpan.start}:{})}};
}

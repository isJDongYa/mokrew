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
import type { inspectPdfContainerFields } from './engine/pdfRuntime/document/pdfContainerFields.js';
import { planPdfLinearizedFirstWindow } from './engine/pdfRuntime/document/pdfLinearizedWindow.js';
import { compilePdfDocumentAst, parsePdfDocumentAst } from './engine/pdfRuntime/document/pdfDocumentAst.js';

const limit=128*1024*1024;

export function pdfFastWebCopy(ast: ReturnType<typeof parsePdfDocumentAst>, signal: AbortSignal) {
  signal.throwIfAborted();
  if(ast.baseModel.originalBytes.length>limit)throw new RangeError('快速 Web 查看支持最大 128 MB 的 PDF。');
  // Full rewriting assigns a new pair of file identifiers if the input had none.
  const issues:ReturnType<typeof inspectPdfContainerFields>=ast.source.containerIssues;
  const invalid=issues?.find(issue=>
    !(issue.objectRef==='trailer' && issue.field==='ID' && issue.reason==='missing-required'));
  if(invalid)throw new Error('源文件无法通过结构校验。'+invalid.objectRef+' /'+invalid.field+' ('+invalid.reason+')');
  const bytes=compilePdfDocumentAst(ast,{mode:'full',linearized:true});
  const verified=parsePdfDocumentAst(bytes,{repairPageTree:false,strictPageTree:true,strictContainers:true,strictLinearization:true,signal});
  const linearization=verified.source.linearization;
  if(!linearization || linearization.status!=='valid' || !('firstPage' in linearization)
    || linearization.pageCount!==ast.model.getPages().length || verified.model.objectReferences.unresolved.length)
    throw new Error('线性化副本的页数、对象引用或首页提示表校验失败。');
  // Reopen the first range in isolation. Parsing the whole file can otherwise
  // hide a missing first-page dependency by resolving it in a later section.
  const end = linearization.firstPage.endOffset;
  const prefix = bytes.subarray(0, Math.max(1024, end));
  const window = planPdfLinearizedFirstWindow(prefix, bytes.length, {signal});
  if (window.kind !== 'first-page' || window.end !== end || window.pageCount !== linearization.pageCount)
    throw new Error('线性化副本无法从首段独立解析首页。');
  signal.throwIfAborted();
  return {base64:bytes.toString('base64'),size:bytes.length,pages:linearization.pageCount,
    firstPageBytes:linearization.firstPage.endOffset};
}

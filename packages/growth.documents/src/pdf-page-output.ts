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
import { createHash } from 'node:crypto';
import type { DocumentEngine } from '@mokrew/contracts/document-engine';
import { record } from '@mokrew/contracts/schema';

// Use the workbench's AST projection, after the calling tool checks document,
// snapshot and extraction permissions. Publish only after its final version check.
export async function renderPdfPageOutput(id:string,provider:DocumentEngine,args:Record<string,unknown>,signal:AbortSignal) {
  const configure=record(args.pdfPageOutput,'PDF 页面输出选项');
  if (args.rect!==undefined||args.resource!==undefined||args.occurrenceId!==undefined ||
      Object.keys(configure).some(key=>!['imageFormat','quality','color','turn','crop','printComments','printForms'].includes(key))) {
    throw new Error('请使用 PDF 整页输出支持的参数。区域提取请单独指定 rect。');
  }
  const {page=1,dpi=144,background='white'}=args;
  const {color='sRGB',turn=0,crop=[0,0,0,0],printComments=true,printForms=true}=configure;
  if (typeof page!=='number'||!Number.isSafeInteger(page)||page<1 || typeof printComments!=='boolean'||typeof printForms!=='boolean')
    throw new TypeError('请指定有效的页码及表单、批注输出选项。');
  const {imageFormat='png',quality}=configure;
  const settings={dpi,background,color,turn,crop,printComments,printForms,imageFormat,
    ...(quality!==undefined||imageFormat==='jpeg'?{quality:quality===undefined?92:quality}:{})};
  const file=record(await provider.project(id,{view:'scan-export',mode:'page',pageNumbers:[page],...settings},signal));
  signal.throwIfAborted();
  if (typeof file.mimeType!=='string'||file.mimeType!=='image/'+imageFormat||typeof file.base64!=='string'||!Number.isInteger(file.width)||!Number.isInteger(file.height))
    throw new Error('PDF 整页输出失败。');
  const bytes=Buffer.from(file.base64,'base64');
  return {bytes,mimeType:file.mimeType,metadata:{mode:'page',page,...settings,mimeType:file.mimeType,
    width:file.width,height:file.height,bytes:bytes.length,
    sha256:createHash('sha256').update(bytes).digest('hex')}};
}

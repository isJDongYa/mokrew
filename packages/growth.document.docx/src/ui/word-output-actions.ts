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
import { readPath } from './word-action-results.js';
import { optionalField, object as obj, stringValue as text } from '@mokrew/contracts/field-values';
import { openPathPicker } from '@mokrew/workbench/ui/path-picker';
import { element } from '@mokrew/workbench/ui/elements';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';
import { wordOutputPages } from './word-output-pages.js';
import { wordDocumentOutput } from './word-document-output.js';
import type { WordEditingContext } from './word-editing.js';

export function openWordOutput(context: WordEditingContext, tools: OfficeTools, anchor: HTMLElement, mode: 'split' | 'merge',
  openLocalWordDocument: (path: string) => Promise<void>) {
  const { app, scope, host } = context;
  const local = (caption: Caption) => officeLabel(app, caption);
  const pages=wordOutputPages();
  const parent=(path?:string)=>path?.replace(/[\\/][^\\/]+$/u,'');
  wordDocumentOutput(tools,anchor,mode,{
    source:async path=>{
      await context.commitInline();
      await context.pending;
      if(context.lifetime.aborted||context.document?.format!=='docx')throw new Error(local(['文稿已关闭','Document closed']));
      const saved=path!==undefined && path!==context.document.path;
      const result=await context.read(saved?{view:'word-output-source',source:path}:{view:'workbench'});
      const identity=saved?result.content:result.document;
      const word=obj(result.content.word);
      if(!identity.path||!identity.version||!word.blocks)throw new Error(local(['请先保存为 DOCX 文档。','Save as DOCX first.']));
      const surface=element('div','document-body office-print-measure');
      surface.style.width='1640px';
      surface.setAttribute('aria-hidden','true');
      host.append(surface);
      try{
        return pages.measure({path:text(identity.path),name:text(identity.name),version:text(identity.version),
          ...optionalField('revision', saved?undefined:result.document.revision)},word,context.pagination.renderWordPapers(word,surface,context.review.mode==='markup',true,true));
      }finally{surface.remove()}
    },
    files:accept=>openPathPicker(app,{kind:'file',extensions:['docx'],multiple:true,...optionalField('workspace', scope.workspace),
      title:local(['添加文件','Add files']),accept:app.tr('confirm'),...optionalField('initialDirectory', parent(context.document?.path)),
      confirm:async paths=>accept(paths)}),
    folder:accept=>openPathPicker(app,{kind:'directory',...optionalField('workspace', scope.workspace),
      title:local(['选择目录','Choose directory']),accept:app.tr('confirm'),...optionalField('initialDirectory', parent(context.document?.path)),
      confirm:async ([path])=>accept(path)}),
    write:async(inputs,folder,name,deadline)=>{
      const result=await app.api('document.save',{...scope,copy:'word-pages',name,inputs:inputs.map(pages.input),folder,deadline}).then(readPath);
      app.refreshFiles([result.path]);
      return result;
    },
    open:async(path,directory)=>{
      if(!directory)return openLocalWordDocument(path);
      openPathPicker(app,{kind:'file',...optionalField('workspace', scope.workspace),...optionalField('initialDirectory', parent(path)),extensions:['docx'],
        title:local(['输出目录','Output directory']),accept:local(['打开','Open']),confirm:async ([target])=>openLocalWordDocument(target)});
    },
  });

}

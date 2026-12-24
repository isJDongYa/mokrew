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
import { finite, isObject, reader, shape, text } from '@mokrew/contracts/response-checks';
import type { Fields } from '@mokrew/contracts/field-values';
import type { OfficeFile } from '@mokrew/document/ui/office-workbench';
import type { Workbench } from '@mokrew/growth.web/ui/web';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { documentInterface } from './document-interface.js';

const readPageSource = reader(shape({id: text, format: text, revision: finite, name: text}), 'page source');
const readPagePreview = reader(shape({document: shape({id: text, format: text, revision: finite, name: text}), content: isObject}), 'document.preview');
const readDocumentAsset = reader(shape({mime: text, base64: text}), 'document.resource');

type Source = { id: string; format: string; revision: number; name: string };

export async function projectOfficePages(app: Workbench, scope: Fields, file: OfficeFile, editor: boolean,
    ui: ReturnType<typeof documentInterface>, signal: AbortSignal) {
  const t=(zh:string,en:string)=>officeLabel(app,[zh,en]);
  const client = editor && /\.pptx$/iu.test(file.name) ? crypto.randomUUID() : undefined;
  const cancel = () => { void app.api('document.cancelPptxOpen', { ...scope, path: file.path, client }).catch(() => {}) };
  signal.throwIfAborted();
  if (client) signal.addEventListener('abort', cancel, { once: true });
  const source = await app.api('document.open', { ...scope, path: file.path, editor,
    ...(client ? { pptxEditorClient: client } : {}) }, client ? undefined : signal).then(readPageSource)
    .finally(() => signal.removeEventListener('abort', cancel));
  try {
    signal.throwIfAborted();
    if(source.format !== 'docx' && source.format !== 'xlsx' && source.format !== 'pptx')throw new Error(t('请选择 Word、Excel 或 PowerPoint 文件。','Choose a Word, Excel or PowerPoint file.'));
    const context={...scope,id:source.id};
    const review=(current:Source)=>{
      if (current.id!==source.id||current.revision!==source.revision)throw new Error(t('来源已修改，请重新选择。','The source changed. Select it again.'));
    };
    const read=async(fields:Fields)=>{
      const result=readPagePreview(await app.api('document.preview',{...context,...fields},signal));
      review(result.document);
      return result.content;
    };
    const resource=async(id:string)=>{
      const asset=readDocumentAsset(await app.api('document.resource',{...context,resource:id.replace(/^echo-resource:/u,''),revision:source.revision},signal));
      return 'data:'+asset.mime+';base64,'+asset.base64;
    };
    const projection=await read({view:'workbench',...(source.format==='docx'?{reviewMode:'final'}:{})});
    const result = await ui.project(source.format, signal, client => client.renderOfficePageImages({
      app, name: file.name, projection, resource, read, signal,
    }));
    review(readPageSource(await app.api('document.status', context, signal)));
    return { input: {kind:'office',name:file.name,files:result.files}, details: result.details.join(' · ') };
  } finally {
    if (client) await app.api('document.releasePptxEditor', {
      ...scope, id:source.id, client, revision:source.revision,
    }).catch(() => {});
  }
}

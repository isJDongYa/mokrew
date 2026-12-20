import type { WordWorkbench } from './word-workbench.js';
import { attachmentThumbnail } from '@mokrew/document/ui/office-attachment-thumbnail';
import { element } from '@mokrew/workbench/ui/elements';
import { numeric, records, stringValue } from '@mokrew/contracts/field-values';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';

const fallbackFormats = ['png', 'jpg', 'jpeg', 'gif'];
const inserted: Caption = ['插入附件', 'Insert attachment'];
const replace: Caption = ['替换对象后备图', 'Replace object fallback image'];

export function renderWordEmbeddedObject(object: Fields, image: (resource: string) => HTMLImageElement,
  local: (label: Caption) => string): HTMLElement {
  const label = stringValue(object.name || object.programId) || local(['嵌入对象', 'Embedded object']);
  const preview = stringValue(object.previewResourceId);
  const surface = element('span', 'word-embedded-object');
  surface.title = label;
  surface.dataset.wordEmbeddedObject = stringValue(object.drawingId ?? object.id);
  if (preview) {
    const picture = image(preview);
    picture.alt = label;
    const width = numeric(object.width);
    const height = numeric(object.height);
    if (width > 0) picture.style.inlineSize = width + 'pt';
    if (height > 0) picture.style.blockSize = height + 'pt';
    surface.append(picture);
  } else surface.append(element('span', 'word-embedded-label', label));
  return surface;
}

export function wordEmbeddedObjectTools(view: WordWorkbench, word: Fields, afterParagraphId: string | undefined,
  editable: boolean, inTable: boolean): HTMLButtonElement[] {
  const { tools } = view;
  const add = tools.action(inserted, 'paperclip', anchor => view.file(inserted, anchor, [], async data => {
    await tools.dispatch({ kind: 'word.insertFileAttachment', fileName: data.name, base64: data.base64, afterParagraphId,
      previewImage: { fileName: 'attachment-preview.png', mimeType: 'image/png', base64: attachmentThumbnail(data.name) } });
  }), { disabled: !editable || inTable || word.documentFamily === 'strict' });
  const objects = embeddedObjects(records(word.blocks));
  const select = tools.action(replace, 'image-up', anchor => {
    const pick = (id: string) => view.file(replace, anchor, fallbackFormats, async data => {
      const picture = new Image();
      picture.src = 'data:' + data.mime + ';base64,' + data.base64;
      await picture.decode();
      await tools.dispatch({ kind: 'word.setEmbeddedObjectPreview', drawingId: id,
        previewImage: { fileName: data.name, mimeType: data.mime, base64: data.base64 } });
    });
    if (objects.length === 1) pick(stringValue(objects[0]!.drawingId));
    else tools.app.popups.menu(anchor.getBoundingClientRect(), objects.map(object => ({
      label: stringValue(object.name) || stringValue(object.drawingId),
      run: () => pick(stringValue(object.drawingId)),
    })));
  }, { disabled: !editable || !objects.length });
  const body:Caption=['插入文件内容','Insert text from file'];
  const content=tools.action(body,'file-input',anchor=>view.file(body,anchor,['docx'],async data=>{
    await tools.dispatch({kind:'word.insertDocumentContent',sourceName:data.name,base64:data.base64,afterParagraphId});
  }),{disabled:!editable||inTable});
  content.title=tools.label(['在当前段落后插入本地 DOCX 正文，沿用当前页面设置。','Insert a local DOCX after this paragraph using the current page layout.']);
  add.title=tools.label(['保留本地文件作为附件。','Keep the local file as an attachment.']);
  const attachments=objects.filter(o=>o.attachmentName);
  const update:Caption=['替换附件文件','Replace attachment file'];
  const change=tools.action(update,'paperclip',anchor=>{
    const pick=(target:Fields)=>view.file(update,anchor,[],async data=>{
      await tools.dispatch({kind:'word.replaceFileAttachment',drawingId:target.drawingId,fileName:data.name,base64:data.base64,
        previewImage:{fileName:'attachment-preview.png',mimeType:'image/png',base64:attachmentThumbnail(data.name)}});
    });
    if(attachments.length===1)pick(attachments[0]!);
    else tools.app.popups.menu(anchor.getBoundingClientRect(),attachments.map(target=>({
      label:stringValue(target.attachmentName),run:()=>pick(target),
    })));
  },{disabled:!editable||!attachments.length});
  return [content,add,select,...(attachments.length?[change]:[])];
}

function embeddedObjects(blocks: Fields[]): Fields[] {
  return blocks.flatMap(block => {
    if (block.drawingKind === 'embedded-object' && block.shapeId) return [block];
    if (block.type === 'table') return records(block.rows).flatMap(row =>
      records(row.cells).flatMap(cell => embeddedObjects(records(cell.blocks))));
    return [];
  });
}

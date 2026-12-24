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
import { itemAt } from '@mokrew/contracts/field-values';
import { deflateSync, inflateSync } from 'node:zlib';
import type { PdfDocumentModel } from '../document/pdfDocumentModel.js';
import { collectPdfAttachmentContexts } from '../document/pdfAttachmentStructure.js';
import { collectPdfCollectionFolders, isPdfCollectionValueField, pdfCollectionFields, supportsPdfCollectionFolderPresentation } from '../document/pdfAttachmentCollection.js';
import { pdfThumbnailPixelLimit } from '../document/pdfAuthoredThumbnail.js';
import { effectivePdfVersion } from '@mokrew/document/pdf/document/pdfVersion';
import { type PdfValue, isPdfDict, isPdfRef } from '@mokrew/document/pdf/syntax/pdfValues';
import { decodePdfAttachmentBase64, validatePdfAttachmentDescription } from './pdfAttachmentEditing.js';
import { encodeFormValue } from './pdfTextAppearanceEditing.js';
import { decodePdfImportedPng } from './pdfPngImport.js';
import { maxPdfObjectNumber, pdfDict, pdfName, pdfRef, pdfStream } from '@mokrew/document/pdf/syntax/pdfObjectValues';

type AttachmentCommand = {attachmentId:string};
type FolderCommand = {folderId:number};
type CollectionChanges = {values:{key:string;value:string | number | null}[]};
type ThumbnailChange = {dataBase64:string|null};
type CollectionField = ReturnType<typeof pdfCollectionFields>[number];
const pngByteLimit = 2 * 1024 * 1024;

function editableAttachment(model: PdfDocumentModel, command: AttachmentCommand) {
  if (typeof command.attachmentId !== 'string') throw new TypeError('请选择有效的 PDF 附件。');
  const attachment = collectPdfAttachmentContexts(model).find((item: {id:string}) => item.id === command.attachmentId);
  if (!attachment?.fileSpecRef || !attachment.embedded) throw new Error('此 PDF 附件没有可编辑的内嵌文件规范。');
  return { ...attachment, fileSpecRef: attachment.fileSpecRef, embedded: attachment.embedded };
}

function pdfCollectionDate(value: unknown) {
  const parts = typeof value === 'string' ? /^(\d{4})-(\d{2})-(\d{2})$/u.exec(value) : null;
  if (!parts) throw new TypeError('集合日期请使用 YYYY-MM-DD 格式。');
  const [, year, month, day] = parts;
  const date = new Date(parts[0]);
  if (!Number.isFinite(date.getTime()) || date.toISOString().slice(0,10) !== value || year === '0000') {
    throw new RangeError('集合日期无效。');
  }
  return 'D:'+year+month+day;
}

function checkedCollectionValue(field: CollectionField, value: unknown): string | number | null {
  if (value === null) return null;
  if (field.type === 'D') return pdfCollectionDate(value);
  if (field.type === 'N') {
    if (typeof value !== 'number' || !Number.isFinite(value)) throw new TypeError('集合字段需要有限的数字。');
    return value;
  }
  if (typeof value !== 'string') throw new TypeError('集合字段需要文本。');
  validatePdfAttachmentDescription(value);
  return encodeFormValue(value);
}

function revisedCollectionValues(model: PdfDocumentModel, original: unknown, command: CollectionChanges) {
  if (!Array.isArray(command.values) || command.values.length < 1 || command.values.length > 64) {
    throw new TypeError('请选择要修改的集合字段。');
  }
  const fields = new Map(pdfCollectionFields(model).filter(field => field.visible && field.editable
    && isPdfCollectionValueField(field) && field.key !== 'Type').map(field => [field.key,field]));
  const existing = model.resolve(original);
  const values:Record<string,PdfValue> = { ...(isPdfDict(existing) ? existing.entries : {}), Type:pdfName('CollectionItem') };
  for (const change of command.values) {
    const field = fields.get(change?.key);
    if (!field) throw new Error('集合字段不可编辑或已重复指定。');
    fields.delete(change.key);
    const value = checkedCollectionValue(field,change.value);
    const subitem = model.resolve(values[field.key]);
    if (isPdfDict(subitem)) {
      const subvalues = { ...subitem.entries };
      if (value === null) delete subvalues.D;
      else subvalues.D = value;
      values[field.key] = pdfDict(subvalues);
    } else if (value === null) delete values[field.key];
    else values[field.key] = value;
  }
  return pdfDict(values);
}

export function planPdfAttachmentCollectionValues(model: PdfDocumentModel, command: AttachmentCommand & CollectionChanges) {
  const attachment=editableAttachment(model,command);
  if (Number(effectivePdfVersion(model))<1.7 || attachment.nameTreeKey===undefined) {
    throw new Error('集合数据需要 PDF 1.7 或更新版本的文档集合附件。');
  }
  const value=revisedCollectionValues(model,attachment.fileSpec.entries.CI,command);
  const ref=pdfRef(maxPdfObjectNumber(model)+1);
  return {objects:[
    { ref,value },
    { ref:attachment.fileSpecRef,value:pdfDict({...attachment.fileSpec.entries,CI:ref}) },
  ]};
}

function editableFolder(model: PdfDocumentModel,command: FolderCommand) {
  if (!supportsPdfCollectionFolderPresentation(model)) throw new Error('此 PDF 版本没有文档集合文件夹。');
  const folder=collectPdfCollectionFolders(model).find(folder=>folder.id===command.folderId);
  if (!folder || !isPdfRef(folder.source)) throw new Error('请选择有效的 PDF 集合文件夹。');
  return {folder,ref:folder.source};
}

export function planPdfCollectionFolderValues(model: PdfDocumentModel,command: FolderCommand & CollectionChanges) {
  const {folder,ref}=editableFolder(model,command);
  const fields=revisedCollectionValues(model,folder.dictionary.entries.CI,command);
  return {objects:[{ref,value:pdfDict({...folder.dictionary.entries,CI:fields})}]};
}

function readThumbnailPng(value: unknown) {
  if (typeof value !== 'string' || value.length > Math.ceil(pngByteLimit/3)*4) throw new RangeError('附件缩略图 PNG 最多 2 MB。');
  const data = decodePdfAttachmentBase64(value);
  if (data.length < 24 || data.length > pngByteLimit
    || data.readUInt32BE(16) * data.readUInt32BE(20) > pdfThumbnailPixelLimit) {
    throw new RangeError('附件缩略图必须是有效的 PNG，且最多 1048576 像素。');
  }
  const image = decodePdfImportedPng(data);
  let samples: Buffer = image.samples;
  if (image.alpha) {
    // Thumbnail images use their color samples directly. Composite PNG opacity
    // against the paper background rather than adding an ignored image mask.
    const count = image.width*image.height;
    const channels = image.colorSpace === 'DeviceGray' ? 1 : 3;
    const colors = inflateSync(samples,{maxOutputLength:count*channels});
    const alpha = inflateSync(image.alpha,{maxOutputLength:count});
    for (let pixel=0;pixel<count;pixel++) {
      const opacity = itemAt(alpha, pixel)/255;
      for (let channel=0;channel<channels;channel++) {
        const offset = pixel*channels+channel;
        colors[offset] = Math.round(itemAt(colors, offset)*opacity + 255*(1-opacity));
      }
    }
    samples = deflateSync(colors);
  }
  return pdfStream(samples,{Type:pdfName('XObject'),Subtype:pdfName('Image'),
    Width:image.width,Height:image.height,ColorSpace:pdfName(image.colorSpace),
    BitsPerComponent:8,Filter:pdfName('FlateDecode')});
}

function reviseThumbnail(model: PdfDocumentModel, owner: {ref:ReturnType<typeof pdfRef>; entries:Record<string,import('@mokrew/document/pdf/syntax/pdfValues').PdfValue>}, command: ThumbnailChange) {
  const entries={...owner.entries};
  if (command.dataBase64===null) {
    delete entries.Thumb;
    return {objects:[{ref:owner.ref,value:pdfDict(entries)}]};
  }
  const value=readThumbnailPng(command.dataBase64);
  const ref=pdfRef(maxPdfObjectNumber(model)+1);
  return {objects:[{ref,value},{ref:owner.ref,value:pdfDict({...entries,Thumb:ref})}]};
}

export function planPdfAttachmentThumbnail(model: PdfDocumentModel, command: AttachmentCommand & ThumbnailChange) {
  const attachment=editableAttachment(model,command);
  if (Number(effectivePdfVersion(model))<2) throw new Error('附件缩略图需要 PDF 2.0。');
  return reviseThumbnail(model,{ref:attachment.fileSpecRef,entries:attachment.fileSpec.entries},command);
}

export function planPdfCollectionFolderThumbnail(model: PdfDocumentModel, command: FolderCommand & ThumbnailChange) {
  const {folder,ref}=editableFolder(model,command);
  return reviseThumbnail(model,{ref,entries:folder.dictionary.entries},command);
}

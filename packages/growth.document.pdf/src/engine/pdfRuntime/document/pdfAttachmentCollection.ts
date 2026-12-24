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
import { omitUndefined } from '@mokrew/contracts/field-values';
import type { PdfEnvironment } from '../pdfTypes.js';
import type { PdfDocumentModel } from './pdfDocumentModel.js';
import { effectivePdfVersion } from '@mokrew/document/pdf/document/pdfVersion';
import { pdfStructureResolvedDict, pdfStructureStringValue } from './pdfDocumentStructureHelpers.js';
import { type PdfValue, isPdfRef } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfThumbnailSource, readPdfThumbnail } from './pdfAuthoredThumbnail.js';
import { pdfIntegerValue, pdfNameValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';

export function pdfCollectionFields(document: PdfDocumentModel) {
  const collection = pdfStructureResolvedDict(document, document.catalog.entries.Collection);
  return readPdfCollectionSchema(document,collection?.entries.Schema);
}

export function readPdfCollectionSchema(document: PdfDocumentModel, value: PdfValue | undefined) {
  const schema = pdfStructureResolvedDict(document,value);
  return Object.entries(schema?.entries ?? {}).flatMap(([key, value]) => {
    const field = pdfStructureResolvedDict(document, value);
    if (!field) return [];
    const get = (entry: string) => document.resolve(field.entries[entry]);
    return [{ key, name:pdfStructureStringValue(get('N')), type:pdfNameValue(get('Subtype')) ?? undefined,
      order:pdfIntegerValue(get('O')) ?? undefined, visible:get('V') !== false, editable:get('E') === true }];
  });
}

type Field = ReturnType<typeof pdfCollectionFields>[number];
export function isPdfCollectionValueField(field: Field) {
  return field.type === 'S' || field.type === 'D' || field.type === 'N';
}

export function readPdfAttachmentCollection(document: PdfDocumentModel, value: PdfValue | undefined, listed: boolean) {
  if (!listed || Number(effectivePdfVersion(document)) < 1.7) return [];
  return readCollectionValues(document,isPdfRef(value) ? value : undefined);
}

function readCollectionValues(document: PdfDocumentModel, value: PdfValue | undefined) {
  const item = pdfStructureResolvedDict(document, value);
  const fields = pdfCollectionFields(document).filter(field => field.visible && isPdfCollectionValueField(field));
  return fields.sort((a,b) => (a.order ?? Infinity) - (b.order ?? Infinity)).map(field => {
    const raw = item?.entries[field.key];
    const subitem = pdfStructureResolvedDict(document,raw);
    const display = document.resolve(subitem ? subitem.entries.D : raw);
    const prefix = pdfStructureStringValue(document.resolve(subitem?.entries.P));
    const typed = field.type === 'N'
      ? typeof display === 'number' && Number.isFinite(display) ? display : undefined
      : pdfStructureStringValue(display);
    return { ...field, value:typed, ...(prefix === undefined ? {} : {prefix}) };
  });
}

type CollectionFolder = {
  id:number;
  parentId?:number;
  name:string;
  description?:string;
  source:PdfValue | undefined;
  dictionary:NonNullable<ReturnType<typeof pdfStructureResolvedDict>>;
};

export function collectPdfCollectionFolders(document: PdfDocumentModel) {
  const collection=pdfStructureResolvedDict(document,document.catalog.entries.Collection);
  const folders: CollectionFolder[]=[];
  const seen=new Set<CollectionFolder['dictionary']>();
  const ids=new Set<number>();
  function append(first: PdfValue | undefined,parentId: number | undefined,depth: number) {
    if (depth>32) return;
    for (let current=first; current && folders.length<2048;) {
      const dictionary=pdfStructureResolvedDict(document,current);
      if (!dictionary || seen.has(dictionary) || seen.size>=4096) return;
      seen.add(dictionary);
      const id=document.resolve(dictionary.entries.ID);
      const name=pdfStructureStringValue(document.resolve(dictionary.entries.Name));
      if (typeof id==='number' && Number.isSafeInteger(id) && id>=0 && name && !ids.has(id)) {
        ids.add(id);
        folders.push(omitUndefined({id,parentId,name,description:pdfStructureStringValue(document.resolve(dictionary.entries.Desc)),
          source:current,dictionary}));
        append(dictionary.entries.Child,id,depth+1);
      }
      current=dictionary.entries.Next;
    }
  }
  append(collection?.entries.Folders,undefined,0);
  return folders;
}

export function hasPdf17AdobeExtensionLevel3(document: PdfDocumentModel) {
  if (effectivePdfVersion(document)!=='1.7') return false;
  const extensions=pdfStructureResolvedDict(document,document.catalog.entries.Extensions);
  const adbe=pdfStructureResolvedDict(document,extensions?.entries.ADBE);
  const base=pdfNameValue(document.resolve(adbe?.entries.BaseVersion));
  const level=pdfIntegerValue(document.resolve(adbe?.entries.ExtensionLevel));
  return base==='1.7' && level!==null && level>=3;
}

export function supportsPdfCollectionFolderPresentation(document: PdfDocumentModel) {
  return Number(effectivePdfVersion(document))>=2 || hasPdf17AdobeExtensionLevel3(document);
}

const folderResource = (id: number) => 'collection-folder-thumbnail:'+id;

export function describePdfCollectionFolders(document: PdfDocumentModel) {
  const presentation=supportsPdfCollectionFolderPresentation(document);
  return collectPdfCollectionFolders(document).map(({id,parentId,name,description,source,dictionary})=>{
    const thumb=dictionary.entries.Thumb;
    const validThumbnail=presentation && isPdfRef(thumb) && pdfThumbnailSource(document,thumb,true);
    const fields=presentation ? readCollectionValues(document,dictionary.entries.CI) : [];
    return {id,parentId,name,description,
      ...(validThumbnail ? {thumbnailResourceId:folderResource(id)} : {}),
      ...(fields.length ? {collectionFields:fields} : {}),
      ...(presentation && isPdfRef(source) ? {canEditThumbnail:true} : {}),
    };
  });
}

export function readPdfCollectionFolderThumbnail(document: PdfDocumentModel,resourceId: string,environmentBonds: PdfEnvironment | undefined) {
  if (!supportsPdfCollectionFolderPresentation(document)) return undefined;
  const folder=collectPdfCollectionFolders(document).find(folder=>folderResource(folder.id)===resourceId);
  const thumb=folder?.dictionary.entries.Thumb;
  return isPdfRef(thumb) ? readPdfThumbnail(document,thumb,environmentBonds,undefined,true) : undefined;
}

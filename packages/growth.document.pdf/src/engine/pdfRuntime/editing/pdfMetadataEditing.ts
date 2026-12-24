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
import { setOptionalField } from '@mokrew/contracts/field-values';
import type { PdfXmpEdit } from '../document/pdfXmpPacket.js';
import type { CatalogWriter, ObjectWriter, Entries } from './pdfCatalogWriter.js';

export type CatalogMetadata={xmp?:PdfXmpEdit;language?:string|null};
type Metadata={values:Readonly<Record<string,string|null>>;syncXmp?:boolean};
import { isPdfDict, isPdfRef, isPdfStream } from '@mokrew/document/pdf/syntax/pdfValues';
import { decodePdfTextString, encodePdfTextStringHex } from '@mokrew/document/pdf/syntax/pdfTextString';
import { pdfDict as dict, pdfName, pdfStream } from '@mokrew/document/pdf/syntax/pdfObjectValues';

import { decodePdfEmbeddedStreamData } from '../filters/pdfEmbeddedStreamData.js';
import { editablePdfXmpProperties, PDF_XMP_MAX_BYTES, writePdfXmpPacket } from '../document/pdfXmpPacket.js';

const infoKeys = { Title:'title', Author:'author', Subject:'description', Keywords:'keywords' } as const;

export function pdfInfoXmpChanges(command: Metadata) {
  if (!command.syncXmp) return undefined;
  const result: PdfXmpEdit = {};
  for (const [key, property] of Object.entries(infoKeys)) {
    if (Object.hasOwn(command.values, key)) setOptionalField(result, property, command.values[key]);
  }
  return Object.keys(result).length ? result : undefined;
}

export function validatePdfMetadataCommand(command: Metadata, validateTextString: (value: string) => void) {
  if (!command.values || typeof command.values !== 'object' || Object.keys(command.values).length === 0) {
    throw new TypeError('PDF metadata edit must include at least one value');
  }
  for (const value of Object.values(command.values)) {
    if (typeof value === 'string') validateTextString(value);
  }
  if (command.syncXmp !== undefined && typeof command.syncXmp !== 'boolean') {
    throw new TypeError('PDF Info synchronization requires a boolean');
  }
  const xmp = pdfInfoXmpChanges(command);
  if (xmp) validatePdfCatalogMetadataCommand({xmp});
}

export function writePdfMetadata({ model, addObject, nextRef }: ObjectWriter, metadata: Metadata['values']) {
  const existingInfoRef = isPdfRef(model.trailer.entries.Info)
    ? model.trailer.entries.Info
    : null;
  const existingInfo = model.resolve(model.trailer.entries.Info);
  const infoRef = existingInfoRef ?? nextRef();
  const infoEntries = isPdfDict(existingInfo)
    ? { ...existingInfo.entries }
    : {};
  for (const [key, value] of Object.entries(metadata)) {
    if (value === null) delete infoEntries[key];
    else if (typeof value === 'string' && decodePdfTextString(value) !== value) {
      infoEntries[key] = Buffer.from(encodePdfTextStringHex(value), 'hex').toString('latin1');
    }
    else infoEntries[key] = value;
  }
  addObject(infoRef, dict(infoEntries));
  return infoRef;
}

export function validatePdfCatalogMetadataCommand(command: CatalogMetadata) {
  if (command.xmp === undefined && command.language === undefined) throw new TypeError('PDF Catalog metadata edit requires a value');
  if (command.xmp !== undefined) {
    if (!command.xmp || typeof command.xmp !== 'object' || Array.isArray(command.xmp) || !Object.keys(command.xmp).length) {
      throw new TypeError('PDF XMP edit requires a property');
    }
    for (const [key, value] of Object.entries(command.xmp)) {
      if (!editablePdfXmpProperties.some(property=>property===key) || (value !== null && (typeof value !== 'string'
        || value.length > 16384 || /[\u0000-\u0008\u000B\u000C\u000E-\u001F\uD800-\uDFFF\uFFFE\uFFFF]/u.test(value)))) {
        throw new TypeError('Invalid PDF XMP property: ' + key);
      }
    }
  }
  if (command.language === undefined || command.language === null) return;
  const language = command.language;
  if (typeof language !== 'string' || language.length > 255 || !/^(?:[A-Za-z]{2,8}|[ix])(?:-[A-Za-z0-9]{1,8})*$/u.test(language)) {
    throw new TypeError('PDF document language requires a BCP 47 tag');
  }
}

export function writePdfCatalogMetadata({ model, pendingDict, replaceEntries, addObject, nextRef }: CatalogWriter & ObjectWriter, { xmp, language }: CatalogMetadata) {
  const root = model.trailer.entries.Root;
  const catalog = isPdfRef(root) && pendingDict(root);
  if (!catalog) throw new Error('PDF Catalog metadata requires an editable indirect Catalog');
  const entries = { ...catalog.entries };
  if (language === null) delete entries.Lang;
  else if (language !== undefined) entries.Lang = language;
  if (xmp) {
    const previous = model.resolve(entries.Metadata);
    if ((entries.Metadata !== undefined || previous!==undefined) && !isPdfStream(previous)) throw new Error('PDF Catalog metadata is not a stream');
    const bytes = previous ? decodePdfEmbeddedStreamData(model.objects,previous,{limits:{maxDecodedBytes:PDF_XMP_MAX_BYTES}}) : undefined;
    const encoded = writePdfXmpPacket(bytes, xmp);
    // Allocate a fresh stream because other PDF objects can share the old Metadata reference.
    const metadataRef = nextRef();
    const streamEntries:Entries = { ...previous?.dict.entries, Type: pdfName('Metadata'), Subtype: pdfName('XML') };
    for (const key of ['Filter', 'DecodeParms', 'DP', 'DL', 'F', 'FFilter', 'FDecodeParms']) delete streamEntries[key];
    addObject(metadataRef, pdfStream(encoded, streamEntries));
    entries.Metadata = metadataRef;
  }
  replaceEntries(root, entries);
}

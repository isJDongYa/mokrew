// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/editing/pdfMetadataEditing.mjs
import { isPdfDict, isPdfRef, isPdfStream, objectKey } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfDict as dict, pdfName, pdfStream } from '@mokrew/document/pdf/syntax/pdfObjectValues';

import { decodePdfEmbeddedStreamData } from '../filters/pdfEmbeddedStreamData.js';
import { editablePdfXmpProperties, PDF_XMP_MAX_BYTES, writePdfXmpPacket } from '../document/pdfXmpPacket.js';

export function validatePdfMetadataCommand(command, validateTextString) {
  if (!command.values || typeof command.values !== 'object' || Object.keys(command.values).length === 0) {
    throw new TypeError('PDF metadata edit must include at least one value');
  }
  for (const value of Object.values(command.values)) {
    if (typeof value === 'string') validateTextString(value);
  }
}

export function writePdfMetadata({ model, addObject, nextRef }, metadata) {
  const existingInfoRef = isPdfRef(model.trailer.entries.Info)
    ? model.trailer.entries.Info
    : null;
  const existingInfo = existingInfoRef
    ? model.objects.get(objectKey(existingInfoRef.objectNumber, existingInfoRef.generationNumber))
    : undefined;
  const infoRef = existingInfoRef ?? nextRef();
  const infoEntries = isPdfDict(existingInfo?.value)
    ? { ...existingInfo.value.entries }
    : {};
  for (const [key, value] of Object.entries(metadata)) {
    if (value === null) delete infoEntries[key];
    else infoEntries[key] = value;
  }
  addObject(infoRef, dict(infoEntries));
  return infoRef;
}

export function validatePdfCatalogMetadataCommand(command) {
  if (command.xmp === undefined && command.language === undefined) throw new TypeError('PDF Catalog metadata edit requires a value');
  if (command.xmp !== undefined) {
    if (!command.xmp || typeof command.xmp !== 'object' || Array.isArray(command.xmp) || !Object.keys(command.xmp).length) {
      throw new TypeError('PDF XMP edit requires a property');
    }
    for (const [key, value] of Object.entries(command.xmp)) {
      if (!editablePdfXmpProperties.includes(key) || (value !== null && (typeof value !== 'string'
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

export function writePdfCatalogMetadata({ model, pendingDict, replaceEntries, addObject, nextRef }, { xmp, language }) {
  const root = model.trailer.entries.Root;
  const catalog = isPdfRef(root) && pendingDict(root);
  if (!catalog) throw new Error('PDF Catalog metadata requires an editable indirect Catalog');
  const entries = { ...catalog.entries };
  if (language === null) delete entries.Lang;
  else if (language !== undefined) entries.Lang = language;
  if (xmp) {
    const previous = model.resolve(entries.Metadata);
    if (entries.Metadata !== undefined && !isPdfStream(previous)) throw new Error('PDF Catalog metadata is not a stream');
    const bytes = previous ? decodePdfEmbeddedStreamData(model.objects,previous,{limits:{maxDecodedBytes:PDF_XMP_MAX_BYTES}}) : undefined;
    const encoded = writePdfXmpPacket(bytes, xmp);
    // Allocate a fresh stream because other PDF objects can share the old Metadata reference.
    const metadataRef = nextRef();
    const streamEntries = { ...previous?.dict.entries, Type: pdfName('Metadata'), Subtype: pdfName('XML') };
    for (const key of ['Filter', 'DecodeParms', 'DP', 'DL', 'F', 'FFilter', 'FDecodeParms']) delete streamEntries[key];
    addObject(metadataRef, pdfStream(encoded, streamEntries));
    entries.Metadata = metadataRef;
  }
  replaceEntries(root, entries);
}

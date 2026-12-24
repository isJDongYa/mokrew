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
import { isExtendedNamespace, extendedType } from './extendedProperties.js';
/** Values in docPropsVTypes are inert. Keep integer and decimal lexemes
 * intact and preserve the distinction between an empty string and vt:null.
 * The public overview only returns the property name, ID and type. */
export type PptxPropertyValue = Readonly<{
  type: string;
  text?: string;
  version?: string;
  baseType?: string;
  size?: number;
  lBounds?: number;
  uBounds?: number;
  children?: readonly PptxPropertyValue[];
}>;

export const pptxScalarPropertyTypes = new Set(['lpstr','lpwstr','bstr','i4','r8','bool','filetime']);
export const pptxVariantNamespaces = new Set([
  'http://purl.oclc.org/ooxml/officeDocument/docPropsVTypes',
  'http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes',
]);

const preciseNumeric = new Set(['i1','i2','int','ui1','ui2','ui4','uint','r4']);
export function propertyScalar(value: PptxPropertyValue) {
  const raw = value.text ?? '';
  if (preciseNumeric.has(value.type) && raw.trim() && Number.isFinite(Number(raw))) return Number(raw);
  return raw;
}

const strictCustom = 'http://purl.oclc.org/ooxml/officeDocument/customProperties';
const transitionalCustom = 'http://schemas.openxmlformats.org/officeDocument/2006/custom-properties';
const ownedTypes = new Set(('variant vector array blob oblob empty null i1 i2 i4 i8 int ui1 ui2 ui4 ui8 uint '
  + 'r4 r8 decimal lpstr lpwstr bstr date filetime bool cy error stream ostream storage ostorage vstream clsid').split(' '));

type Element = {name:{namespaceUri:string;localName:string}};
// Only the custom property document and its declared VT children belong to
// this writer. Preserve foreign future types and private child attributes.
export function ownedPptxCustomValue(root: Element | undefined, owner: Element | undefined, current: Element): boolean {
  if (!root || root.name.localName!=='Properties') return false;
  const custom = root.name.namespaceUri;
  const extended = isExtendedNamespace(custom);
  if (!extended && custom!==strictCustom && custom!==transitionalCustom) return false;
  if (current===root) return true;
  if (owner===root) return current.name.namespaceUri===custom && (extended ? !!extendedType(current.name.localName) : current.name.localName==='property');
  const variant = custom.slice(0,custom.lastIndexOf('/')+1)+'docPropsVTypes';
  return !!owner && current.name.namespaceUri===variant && ownedTypes.has(current.name.localName) && (
    (owner.name.namespaceUri===custom && (extended ? extendedType(owner.name.localName)===current.name.localName
      : owner.name.localName==='property' && current.name.localName!=='variant'))
    || (owner.name.namespaceUri===variant && ['vector','array','variant'].includes(owner.name.localName)));
}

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
import type { PptxPropertyValue } from './customPropertyValue.js';

export const extendedPropertiesNode = 'pptx:presentation:extended-properties';
export const extendedNamespaces = {
  strict: 'http://purl.oclc.org/ooxml/officeDocument/extendedProperties',
  transitional: 'http://schemas.openxmlformats.org/officeDocument/2006/extended-properties',
} as const;
export type ExtendedValue = string | boolean | number | PptxPropertyValue;

const types = new Map<string, string>();
for (const key of ['Template', 'Manager', 'Company', 'PresentationFormat', 'HyperlinkBase', 'Application', 'AppVersion']) types.set(key, 'lpwstr');
for (const key of ['Pages', 'Words', 'Characters', 'Lines', 'Paragraphs', 'Slides', 'Notes', 'TotalTime',
  'HiddenSlides', 'MMClips', 'CharactersWithSpaces', 'DocSecurity']) types.set(key, 'i4');
for (const key of ['ScaleCrop', 'LinksUpToDate', 'SharedDoc', 'HyperlinksChanged']) types.set(key, 'bool');
for (const key of ['HeadingPairs', 'HLinks', 'TitlesOfParts']) types.set(key, 'vector');
types.set('DigSig', 'blob');

export const extendedType = (key: string) => types.get(key);
export const extendedVectorBase = (name: string) => name === 'TitlesOfParts' ? 'lpstr' : 'variant';
export const isExtendedNamespace = (uri: string) => uri === extendedNamespaces.strict || uri === extendedNamespaces.transitional;

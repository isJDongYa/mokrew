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
import { OOXML_NAMESPACE as ns } from '@mokrew/document/opc/ooxml/namespaces';
import { attr, children, structure, text, type Element } from './linkedExtension.js';
import type { SourceFeature } from './sourceExtensionHost.js';

export const codeService = 'http://schemas.microsoft.com/office/spreadsheetml/2023/externalCodeService';
export const codeServiceImages = 'http://schemas.microsoft.com/office/spreadsheetml/2025/externalCodeService2';

export const compatibilityVersion = 'http://schemas.microsoft.com/office/spreadsheetml/2024/workbookCompatibilityVersion';

const declarations = [
  {namespace: compatibilityVersion, key: 'version', uri: '{D14903EA-33C4-47F7-8F05-3474C54BE107}'},
  {namespace: codeService, key: 'externalCodeService', uri: '{FA53438D-04C0-449E-B49E-183307DE486D}'},
  {namespace: codeServiceImages, key: 'externalCodeServiceImageAsInput', uri: '{197E6ECD-B69A-414C-8033-1280256DF6DC}'},
] as const;
const reserved = (node: Element) => declarations.find(item => item.namespace === node.name.namespaceUri &&
  item.key === node.name.localName);

// XSD whitespace excludes non-breaking spaces, and -0 and +0 are equal.
function unsigned(node: Element, key: string, fallback?: number) {
  const word = attr(node,key);
  if (word === undefined && fallback !== undefined) return fallback;
  if (word === undefined || !/^[\t\r\n ]*[+-]?\d+[\t\r\n ]*$/u.test(word) ||
      Number(word) < 0 || Number(word) > 0xffffffff) throw new Error('invalid '+key+' unsignedInt');
  return Number(word) || 0;
}

// [MS-XLSX] §§2.2.4.11, 2.6.247–248, 2.6.259–260 and 2.6.264–265. Inert
// workbook declarations, never requests to execute code or export images.
export function workbookSettings(workbook: Element): SourceFeature[] {
  const main = workbook.name.namespaceUri;
  const listCount = children(workbook,main,'extLst').length;
  const items: SourceFeature[] = [];
  const seen = new Set<string>();
  const pending = [workbook];
  const fail = (): never => {throw new Error('invalid workbook settings extension host')};
  while (pending.length) {
    const parent = pending.pop();
    if (!parent) break;
    for (const node of children(parent)) {
      if (reserved(node)) fail();
      if (node.name.namespaceUri !== main) continue;
      if (node.name.localName !== 'extLst') {
        if (node.children.length && node.name.localName !== 'definedNames') pending.push(node);
        continue;
      }
      for (const ext of children(node)) {
        if (reserved(ext)) fail();
        const uri = attr(ext, 'uri')?.toUpperCase();
        const declaration = declarations.find(item => item.uri === uri);
        // Do not descend into private payloads, including nested lookalikes.
        const payload = children(ext);
        if (!declaration && !payload.some(child => reserved(child))) continue;
        if (!declaration || listCount !== 1 || seen.has(declaration.uri) || parent !== workbook || ext.name.namespaceUri !== main ||
            ext.name.localName !== 'ext' || payload.length !== 1 || text(ext).trim() ||
            ext.attributes.some(({name}) => name.namespaceUri !== ns.xmlns && (name.namespaceUri || name.localName !== 'uri')) ||
            reserved(itemAt(payload, 0)) !== declaration) return fail();
        seen.add(declaration.uri);
        const value = itemAt(payload, 0);
        const common = {element: declaration.key, namespaceUri: declaration.namespace, uri: declaration.uri};
        if (declaration.namespace === compatibilityVersion) {
          structure(value, ['warnBelowVersion', 'setVersion'], []);
          const warnBelowVersion = unsigned(value, 'warnBelowVersion', 0);
          const setVersion = attr(value, 'setVersion') === undefined ? undefined : unsigned(value, 'setVersion');
          if (setVersion !== undefined && setVersion < warnBelowVersion)
            throw new Error('setVersion must not be below warnBelowVersion');
          items.push({kind:'workbook-compatibility-version', ...common, warnBelowVersion,
            warnBelowVersionSpecified: attr(value, 'warnBelowVersion') !== undefined,
            ...(setVersion !== undefined && {setVersion})});
        } else if (declaration.namespace === codeService) {
          structure(value, ['autoShow','timeout'], []);
          items.push({kind:'external-code-service', ...common,
            autoShow: unsigned(value, 'autoShow', 1), autoShowSpecified: attr(value, 'autoShow') !== undefined,
            ...(attr(value, 'timeout') !== undefined && {timeout: unsigned(value, 'timeout')})});
        } else {
          structure(value, ['maxWidth','maxHeight'], []);
          items.push({kind:'external-code-service-image', ...common,
            maxWidth: unsigned(value, 'maxWidth', 0), maxWidthSpecified: attr(value, 'maxWidth') !== undefined,
            maxHeight: unsigned(value, 'maxHeight', 0), maxHeightSpecified: attr(value, 'maxHeight') !== undefined});
        }
      }
    }
  }
  return items;
}

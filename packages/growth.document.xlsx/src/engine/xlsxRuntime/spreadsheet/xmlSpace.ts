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
import type { OoxmlElementSource } from '@mokrew/document/opc/ooxml/index';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';

// Source declarations stay distinct from an inherited or absent value.
export function readXlsxXmlSpace(element:OoxmlElementSource|undefined, owner:string):'default'|'preserve'|undefined {
  const value=getOoxmlAttribute(element,OOXML_NAMESPACE.xml,'space');
  if(value!==undefined && value!=='default' && value!=='preserve')
    throw new Error('XLSX '+owner+' xml:space is invalid: '+value);
  return value;
}

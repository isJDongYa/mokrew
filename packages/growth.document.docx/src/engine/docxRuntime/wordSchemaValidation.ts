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
import type { WordConformance } from '@mokrew/contracts/word-conformance';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { ooxmlSchemaProfile, readOoxmlSchemaDefinition } from '@mokrew/document/opc/ooxml/schemaValidation';
export { validateOoxmlSchema as validateWordSchema } from '@mokrew/document/opc/ooxml/schemaValidation';

export function wordSchemaConversion(source: WordConformance, target: WordConformance) {
  const from = ooxmlSchemaProfile(source);
  const to = ooxmlSchemaProfile(target);
  const name = (path: string) => path.slice(path.lastIndexOf('/') + 1);
  const targetFiles = new Map([...to.paths].map(([ns, path]) => [name(path), ns]));
  const namespaces = new Map<string, string>();
  const migrationNamespaces = new Set<string>();
  for (const [uri, path] of from.paths) {
    const matched = targetFiles.get(name(path));
    if (!matched) migrationNamespaces.add(uri);
    else if (matched !== uri) namespaces.set(uri, matched);
  }
  const sourceWml = from.paths.get(source === 'strict' ? OOXML_NAMESPACE.strictWordprocessingml : OOXML_NAMESPACE.wordprocessingml);
  if (!sourceWml) throw new Error('WordprocessingML schema is missing for ' + source);
  const wordSchema = readOoxmlSchemaDefinition(sourceWml);
  const types = new Map<string, string>();
  for (const [declaration] of wordSchema.matchAll(/<xsd:element\b[^>]*>/gu)) {
    const element = /\bname="([^"]+)"/u.exec(declaration)?.[1];
    if (!element) continue;
    const type = /\btype="([^"]+)"/u.exec(declaration)?.[1] ?? '';
    const previous = types.get(element);
    types.set(element, previous === undefined || previous === type ? type : '');
  }
  const onOff = new Set([...types].filter(([, type]) => type === 'CT_OnOff').map(([element]) => element));
  return { namespaces, migrationNamespaces, onOff };
}


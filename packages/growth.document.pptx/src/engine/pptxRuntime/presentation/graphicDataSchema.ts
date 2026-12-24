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
import { optionalField } from '@mokrew/contracts/field-values';
import type { OoxmlElementSource } from '@mokrew/document/opc/ooxml/index';
import { OOXML_NAMESPACE as ns } from '@mokrew/document/opc/ooxml/namespaces';
import {
  ooxmlSchemaProfile, readOoxmlSchemaDefinition, validateOoxmlSchema, type OoxmlSchemaFamily,
} from '@mokrew/document/opc/ooxml/schemaValidation';
import {
  childOoxmlElements, getOoxmlAttribute, parseOoxmlXml,
} from '@mokrew/document/opc/ooxml/xmlAst';

import { standalone, type Node } from './schemaMarkup.js';

type Hit = {
  part: string; xpath: string; namespace: string; name: string; uri?: string;
  status: 'host-schema' | 'payload-schema' | 'skipped' | 'undeclared';
  schema?: string;
};
type Definition = { imports: Set<string>; globals: Set<string> };
type Profile = ReturnType<typeof ooxmlSchemaProfile>;
const definitions = new Map<string, Definition>();
const xsd = 'http://www.w3.org/2001/XMLSchema';
const children = (node: OoxmlElementSource) => childOoxmlElements(node);

function definition(path: string) {
  const cached = definitions.get(path);
  if (cached) return cached;
  const [schema] = children(parseOoxmlXml(readOoxmlSchemaDefinition(path), path));
  const result: Definition = { imports: new Set<string>(), globals: new Set<string>() };
  for (const item of schema ? children(schema) : []) {
    if (item.name.namespaceUri !== xsd) continue;
    const name = getOoxmlAttribute(item, '', 'name');
    if (name && item.name.localName === 'element') result.globals.add(name);
    const imported = getOoxmlAttribute(item, '', 'namespace');
    if (imported && item.name.localName === 'import') result.imports.add(imported);
  }
  definitions.set(path, result);
  return result;
}

// Lax validation sees declarations in the host import graph only. An
// available, separate schema (e.g. 2026 legacyDrawing) must still be used.
function imports(profile: Profile, root: string) {
  const loaded = new Set([root]);
  for (const uri of loaded) {
    const path = profile.paths.get(uri);
    if (path) for (const next of definition(path).imports) loaded.add(next);
  }
  return loaded;
}

export function graphicDataChecks(family: OoxmlSchemaFamily, iso2026?: Uint8Array, signal?: AbortSignal) {
  const profile = ooxmlSchemaProfile(family, iso2026);
  const drawing = family === 'strict' ? ns.strictDrawingml : ns.drawingml;
  const presentation = family === 'strict' ? ns.strictPresentationml : ns.presentationml;
  const canvas = family === 'strict' ? ns.strictLockedCanvas : ns.lockedCanvas;
  const samples: Hit[] = [];
  const report = { policy: iso2026 ? 'lax' : 'strict', inspected: 0, skipped: 0, samples };
  const check = (part: string, xml: string, emit: (issue: {part: string; detail: string; xpath?: string}) => void) => {
    if (!xml.includes('graphicData')) return;
    const [root] = children(parseOoxmlXml(xml, part));
    if (!root || root.name.namespaceUri !== presentation && root.name.namespaceUri !== drawing) return;
    const loaded = imports(profile, root.name.namespaceUri);
    const parents: Node[] = [];
    const separate = new Map<string, Uint8Array>();
    const walk = (parent: Node, current: string) => {
      const graphic = parent.name.namespaceUri === drawing && parent.name.localName === 'graphicData'
        && parents.at(-1)?.name.namespaceUri === drawing && parents.at(-1)?.name.localName === 'graphic';
      parents.push(parent);
      const numbers = new Map<string, number>();
      for (const node of children(parent)) {
        const { namespaceUri: namespace, localName: name, qualifiedName } = node.name;
        const ordinal = (numbers.get(qualifiedName) ?? 0) + 1;
        numbers.set(qualifiedName, ordinal);
        const xpath = current + '/' + qualifiedName + '[' + ordinal + ']';
        if (!graphic) {
          if ((namespace === presentation || namespace === drawing) && name !== 'extLst') walk(node, xpath);
          continue;
        }
        const path = profile.paths.get(namespace);
        const declared = path && definition(path).globals.has(name);
        const status = declared ? loaded.has(namespace) ? 'host-schema' : 'payload-schema'
          : iso2026 ? 'skipped' : 'undeclared';
        report.inspected++;
        if (status === 'skipped') report.skipped++;
        if (report.samples.length < 100) report.samples.push({
          part, xpath, namespace, name, ...optionalField('uri', getOoxmlAttribute(parent, '', 'uri')), status,
          ...(declared ? { schema: path.slice(path.lastIndexOf('/') + 1) } : {}),
        });
        if (status === 'payload-schema' && iso2026) separate.set(xpath, standalone(node, parents));
        // A locked canvas can itself own graphic frames. Only enter known
        // drawing carriers, never arbitrary opaque payloads with similar tags.
        if (declared && ((namespace === canvas && name === 'lockedCanvas')
          || (namespace === drawing && name === 'graphic'))) walk(node, xpath);
      }
      parents.pop();
    };
    walk(root, '/' + root.name.qualifiedName);
    if (separate.size) validateOoxmlSchema(separate, [...separate.keys()].map(path => ({ path, contentType: 'application/xml' })),
      family, signal, { ...optionalField('iso2026', iso2026), onIssue(issue) {
        const suffix = issue.xpath?.replace(/^\/[^/]+/u, '') ?? '';
        emit({ part, xpath: issue.part + suffix, detail: issue.detail });
      } });
  };
  return { check, report };
}

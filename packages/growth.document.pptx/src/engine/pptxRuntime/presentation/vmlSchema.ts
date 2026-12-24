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
import type { parseOoxmlPackageModel } from '@mokrew/document/opc/ooxml/packageModel';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import {
  ooxmlSchemaProfile, prepareOoxmlSchemaXml, validateOoxmlSchema, type OoxmlSchemaFamily,
} from '@mokrew/document/opc/ooxml/schemaValidation';
import {
  childOoxmlElements, decodeOoxmlXmlSource, parseOoxmlXml,
} from '@mokrew/document/opc/ooxml/xmlAst';
import { standalone, type Node } from './schemaMarkup.js';

type Part = { path: string; contentType?: string };
type Issue = { part: string; xpath?: string; detail: string; code?: string; relationshipId?: string };
type DrawingSample = { part: string; roots: number; references: number; schemaFiles: string[] };
type Link = { id: string; type: string; targetMode: string; resolvedTarget: string };
const legacyType = 'application/vnd.openxmlformats-officedocument.vmldrawing';
const v = 'urn:schemas-microsoft-com:vml', o = 'urn:schemas-microsoft-com:office:office';
const ppt = 'urn:schemas-microsoft-com:office:powerpoint';
const r = OOXML_NAMESPACE.relationshipAttributes;
const diagramText = 'http://schemas.microsoft.com/office/2006/relationships/legacyDiagramText';
const image = r + '/image';
const nodes = (n: OoxmlElementSource) => childOoxmlElements(n);

// Transitional VML text boxes may contain w:txbxContent. Any image
// references on the embedded section's page borders are still owned by
// the drawing part. Neither their attributes nor v:imagedata's r:href
// name a hyperlink (ECMA-376 Part 4, imagedata).
function imageReference(uri: string, owner: string, namespace: string, local: string) {
  if (uri===OOXML_NAMESPACE.wordprocessingml && namespace===r) {
    return owner==='top' && ['topLeft','topRight'].includes(local)
      || owner==='bottom' && ['bottomLeft','bottomRight'].includes(local);
  }
  if (uri!==v || !['imagedata','fill','stroke'].includes(owner)) return false;
  return namespace===r && (local==='id' || owner==='imagedata' && ['pict','href'].includes(local))
    || namespace===o && local==='relid';
}

export function isVmlDrawing(part: Part) {
  return part.contentType?.toLowerCase() === legacyType;
}

// A legacy VML part has an unqualified xml container. The transitional
// annex defines its child declarations, not an XSD for the container.
export function validateVmlDrawings(entries: ReadonlyMap<string,Uint8Array>, parts: readonly Part[],
  model: ReturnType<typeof parseOoxmlPackageModel>, family: OoxmlSchemaFamily, emit: (issue: Issue) => void,
  iso2026?: Uint8Array, signal?: AbortSignal) {
  const samples: DrawingSample[] = [];
  const report = { checkedParts: 0, roots: 0, references: 0, samples };
  for (const {path:part} of parts.filter(isVmlDrawing)) {
    signal?.throwIfAborted();
    report.checkedParts++;
    const sample: DrawingSample = {part,roots:0,references:0,schemaFiles:[]};
    if (report.samples.length<100) report.samples.push(sample);
    if (family!=='transitional') {
      emit({part,code:'vml-strict',detail:'VML drawings require Transitional markup'});
      continue;
    }
    let wrapper: Node | undefined;
    try {
      const bytes = entries.get(part);
      if (!bytes) throw new Error('Missing PPTX VML drawing');
      const source = parseOoxmlXml(decodeOoxmlXmlSource(bytes),part);
      const projected = prepareOoxmlSchemaXml(source,ooxmlSchemaProfile(family,iso2026).namespaces);
      [wrapper] = nodes(parseOoxmlXml(projected,part));
      if (!wrapper || wrapper.name.namespaceUri || wrapper.name.localName!=='xml') {
        emit({part,code:'vml-container',detail:'Expected an unqualified xml drawing container'});
        continue;
      }
    } catch (error) {
      emit({part,code:'vml-container',detail:error instanceof Error ? error.message : String(error)});
      continue;
    }
    const links = new Map<string,Link>();
    const source = model.relationshipSets.find(set=>set.sourcePart===part);
    for (const rel of (source?.relationships ?? [])) links.set(rel.id,rel);
    const fragments = new Map<string,Buffer>();
    function visit(parent: Node, xpath: string) {
      const siblings = new Map<string,number>();
      for (const child of nodes(parent)) {
        const {qualifiedName:key,namespaceUri:uri,localName:name} = child.name;
        const index = (siblings.get(key) ?? 0) + 1;
        siblings.set(key,index);
        const path = xpath+'/'+key+'['+index+']';
        if (parent===wrapper) {
          if (uri!==v && uri!==o) {
            emit({part,xpath:path,code:'vml-root',detail:'Unsupported VML drawing child '+key});
            continue;
          }
          fragments.set(path,standalone(child,[wrapper]));
        }
        const legacyText = uri===ppt && name==='textdata';
        for (const attr of child.attributes) {
          const local = attr.name.localName, namespace = attr.name.namespaceUri;
          if (legacyText ? namespace || local!=='id' : !imageReference(uri,name,namespace,local)) continue;
          const link = links.get(attr.value);
          sample.references++;
          const invalid = !link || link.type!==(legacyText?diagramText:image)
            || (link.targetMode==='External' ? legacyText : !entries.has(link.resolvedTarget.replace(/[?#].*$/u,'')));
          if (invalid) emit({part,xpath:path+'/@'+attr.name.qualifiedName,relationshipId:attr.value,
            code:'vml-reference',detail:'Invalid '+(legacyText?'legacy text':'image')+' relationship '+attr.value});
        }
        visit(child,path);
      }
    }
    visit(wrapper,'/xml');
    if (fragments.size) validateOoxmlSchema(fragments,[...fragments.keys()].map(path=>({path,contentType:'application/xml'})),
      family,signal,{...optionalField('iso2026', iso2026),
        onSchema(_,schema) { if (!sample.schemaFiles.includes(schema)) sample.schemaFiles.push(schema); },
        onSkip(xpath) { emit({part,xpath,code:'vml-schema',detail:'No matching VML schema'}); },
        onIssue(issue) {
          const suffix = issue.xpath?.replace(/^\/[^/]+/u,'') ?? '';
          emit({part,xpath:issue.part+suffix,code:'vml-schema',detail:issue.detail});
        },
      });
    sample.roots = fragments.size;
    report.roots += sample.roots;
    report.references += sample.references;
  }
  return report;
}

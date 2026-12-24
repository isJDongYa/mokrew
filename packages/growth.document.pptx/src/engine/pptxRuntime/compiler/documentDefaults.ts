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
import { readArchiveText, writeArchiveText } from '@mokrew/document/opc/opc/package';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import { OOXML_NAMESPACE as ns } from '@mokrew/document/opc/ooxml/namespaces';
import { ooxmlElement, ooxmlName, parseOoxmlXml, serializeOoxmlXml, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { allocateRelationshipId, firstChildInNamespace, insertBeforeNamedChildren, relativeTarget, root } from '../presentation/editorXmlSupport.js';
import { inspectPptxPackage, pptxRelationshipsFor } from '../presentation/package.js';
import { openPptxPresentationPropertiesPart } from '../presentation/presentationPropertiesPart.js';
import type { RecentColor } from '../ast/documentDefaults.js';

type Entries = Map<string,Uint8Array>;
type Model = { partPath:string; declaredConformance?:'strict'|'transitional'|'unknown'; tableStyles:{ defaultId?:string; source?:{partPath:string} }; recentColors?:readonly RecentColor[] };

function writeColors(entries: Entries, colors: readonly RecentColor[]) {
  const part = openPptxPresentationPropertiesPart(entries);
  const { settings, profile } = part;
  const old = firstChildInNamespace(settings,'clrMru',profile.presentationml);
  const list = ooxmlElement(ooxmlName(settings.name.prefix,'clrMru',profile.presentationml));
  setOoxmlAttribute(list,ooxmlName('xmlns','a',ns.xmlns),profile.drawingml);
  list.children = colors.map(color => {
    if (color.kind !== 'srgbClr' || color.transforms.length) throw new Error('Expected authored PPTX document swatch');
    const node = ooxmlElement(ooxmlName('a','srgbClr',profile.drawingml));
    setOoxmlAttribute(node,ooxmlName('','val',''),color.components.val);
    return node;
  });
  if (old) settings.children.splice(settings.children.indexOf(old),1,list);
  else insertBeforeNamedChildren(settings,list,['extLst']);
  part.write();
}

function writeDefaultStyle(entries: Entries, catalog: Model['tableStyles']) {
  const { parts, profile, packageModel } = inspectPptxPackage(entries);
  if (!catalog.source) throw new Error('Missing PPTX table style source');
  const path = catalog.source.partPath;
  const create = !parts.tableStyles;
  if (create ? entries.has(path) : parts.tableStyles.partPath !== path) throw new Error('PPTX table styles part changed before compilation');
  const xml = create ? '<a:tblStyleLst xmlns:a="'+profile.drawingml+'"/>' : readArchiveText(entries,path);
  const document = parseOoxmlXml(xml,path);
  const styles = root(document);
  if (styles.name.localName !== 'tblStyleLst' || styles.name.namespaceUri !== profile.drawingml) {
    throw new Error('Invalid PPTX table styles root');
  }
  setOoxmlAttribute(styles,ooxmlName('','def',''),catalog.defaultId);
  writeArchiveText(entries,path,serializeOoxmlXml(document));
  if (!create) return;
  updateOoxmlContentTypes(entries, {
    overrides:{[path]:'application/vnd.openxmlformats-officedocument.presentationml.tableStyles+xml'},
  });
  const owner = parts.presentation;
  const id = allocateRelationshipId(pptxRelationshipsFor(packageModel,owner));
  updateOoxmlRelationships(entries,owner,{upsert:[{id,type:profile.documentRelationships+'/tableStyles',
    target:relativeTarget(owner,path),targetMode:'Internal'}]});
}

export function writeDocumentDefaults(entries: Entries, model: Model, fields: readonly string[]) {
  if (fields.includes('declaredConformance')) {
    if (model.declaredConformance === 'unknown') throw new TypeError('Cannot write an unrecognized conformance');
    const document=parseOoxmlXml(readArchiveText(entries,model.partPath),model.partPath);
    setOoxmlAttribute(root(document),ooxmlName('','conformance',''),model.declaredConformance);
    writeArchiveText(entries,model.partPath,serializeOoxmlXml(document));
  }
  if (fields.includes('recentColors')) writeColors(entries,model.recentColors ?? []);
  if (fields.includes('defaultTableStyleId')) writeDefaultStyle(entries,model.tableStyles);
}

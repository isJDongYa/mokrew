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
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { readArchiveText, writeArchiveText, writeOoxmlArchive } from '@mokrew/document/opc/opc/package';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import { getOoxmlAttribute, parseOoxmlXml, serializeOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { firstChildInNamespace, root } from '../presentation/editorXmlSupport.js';
import { inspectPptxPackage, pptxRelationshipsFor } from '../presentation/package.js';
import { removeImportedLinks } from '../presentation/selectionLinks.js';
import { validatePptxPackageForSave } from '../presentation/validation.js';

type Link = { id: string; type: string; target: string; targetMode: 'Internal' | 'External'; resolvedTarget: string };
type Node = OoxmlXmlElement;
type Page = { id: string; partPath: string; relationshipId: string };

// This is an explicit exchange format, never the backing store for a copy.
// Walk outwards from the selected pages only. Rebuild the package root so
// document properties, signatures, macros, custom shows and previews stay out.
export function compilePptxSlideFragment(entries: ReadonlyMap<string, Uint8Array>, ids: readonly string[]) {
  return writeOoxmlArchive(selectedPptxSlideParts(entries, ids));
}

export function selectedPptxSlideParts(entries: ReadonlyMap<string, Uint8Array>, ids: readonly string[]) {
  const { parts, packageModel, profile } = inspectPptxPackage(entries);
  const main = parts.presentation;
  const pages: readonly Page[] = parts.slides;
  const byId = new Map(pages.map(page => [page.id, page]));
  const selected = ids.map(id => {
    const page = byId.get(id);
    if (!page) throw new Error('复制的幻灯片已失效，请重新复制。');
    return page;
  });
  const omitted = new Set(pages.filter(page => !ids.includes(page.id)).map(page => page.partPath));
  const output = new Map<string, Uint8Array>();
  writeArchiveText(output, '[Content_Types].xml', '<Types xmlns="' + OOXML_NAMESPACE.contentTypes + '"/>');
  const overrides: Record<string, string> = {};
  const links = (part: string): readonly Link[] => pptxRelationshipsFor(packageModel, part);
  const target = (link: Link) => link.resolvedTarget.replace(/[?#].*$/u, '');
  const pending = new Set(selected.map(page => page.partPath));
  const mainLinks = links(main);
  const need = (suffix: string) => {
    for (const link of mainLinks) {
      if (link.targetMode === 'Internal' && link.type.endsWith('/' + suffix)) pending.add(target(link));
    }
  };
  need('tableStyles');
  for (const part of pending) {
    if (part === main || omitted.has(part)) throw new Error('幻灯片片段包含未选中的页面。');
    const data = entries.get(part);
    if (!data) throw new Error('幻灯片依赖缺失 ' + part);
    const contentType = ooxmlContentTypeForPart(packageModel.contentTypes, part);
    if (!contentType) throw new Error('幻灯片依赖缺少内容类型 ' + part);
    overrides[part] = contentType;
    const removed = new Set<string>();
    const keep = links(part).filter(link => {
      if (link.targetMode === 'External') return true;
      const path = target(link);
      if (omitted.has(path)) { removed.add(link.id); return false }
      if (link.type.endsWith('/comments')) { need('commentAuthors'); need('authors') }
      pending.add(path);
      return true;
    });
    if (removed.size) {
      const xml = parseOoxmlXml(readArchiveText(entries, part), part);
      removeImportedLinks(xml, removed, removed, profile.relationshipAttributes);
      writeArchiveText(output, part, serializeOoxmlXml(xml));
    } else output.set(part, data);
    if (keep.length) updateOoxmlRelationships(output, part, { upsert: keep });
  }

  const allowed = mainLinks.filter(rel => rel.targetMode === 'Internal' && pending.has(target(rel)));
  const relationshipIds = new Set(allowed.map(link => link.id));
  const document = parseOoxmlXml(readArchiveText(entries, main), main);
  const presentation: Node = root(document);
  const pml = profile.presentationml;
  const lists = new Set(['sldMasterIdLst', 'notesMasterIdLst', 'sldIdLst']);
  const keepNodes = new Set([...lists, 'sldSz', 'notesSz', 'defaultTextStyle']);
  const relationOf = (node: Node): string => getOoxmlAttribute(node, profile.relationshipAttributes, 'id') ?? '';
  presentation.children = presentation.children.filter(child => {
    if (child.kind !== 'element' || child.name.namespaceUri !== pml || !keepNodes.has(child.name.localName)) return false;
    if (!lists.has(child.name.localName)) return true;
    child.children = child.children.filter(item => item.kind === 'element' && item.name.namespaceUri === pml && relationshipIds.has(relationOf(item)));
    return child.children.length > 0;
  });
  const roster = firstChildInNamespace(presentation, 'sldIdLst', pml);
  if (!roster) throw new Error('PPTX clipboard slide list is missing');
  const declarations = new Map(roster.children.filter(node => node.kind === 'element').map(node => [relationOf(node), node]));
  roster.children = selected.map(page => {
    const node = declarations.get(page.relationshipId);
    if (!node) throw new Error('选中页面缺少合法的页面声明。');
    return node;
  });
  writeArchiveText(output, main, serializeOoxmlXml(document));
  overrides[main] = 'application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml';
  updateOoxmlContentTypes(output, { overrides });
  updateOoxmlRelationships(output, main, { upsert: allowed });
  updateOoxmlRelationships(output, '', { upsert: [{
    id: 'rPresentation', type: profile.documentRelationships + '/officeDocument', target: main, targetMode: 'Internal',
  }] });
  validatePptxPackageForSave(output);
  return output;
}

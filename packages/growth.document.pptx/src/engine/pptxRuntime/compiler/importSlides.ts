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
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { readArchiveText, writeArchiveText } from '@mokrew/document/opc/opc/package';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import { cloneOoxmlNode, ooxmlElement, ooxmlName, parseOoxmlXml, serializeOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { firstChildInNamespace, insertBeforeNamedChildren, insertElementAt, root } from '../presentation/editorXmlSupport.js';

/** Compile an already allocated native slide import into the presentation's OPC parts. */
export function writePptxImportedSlides(entries: Map<string, Uint8Array>, edit: import('../presentationTypes.js').PresentationSnapshot['structuralEdits'][number]) {
  const { masters, slides: declarations, relationshipAttributes, presentationPart, position } = edit;
  if (!edit.parts || !masters || !declarations || !relationshipAttributes || !presentationPart || typeof position !== 'number')
    throw new Error('Incomplete PPTX slide import');
  const overrides: Record<string,string> = {};
  for (const part of edit.parts) {
    if (typeof part === 'string' || !part.contentType) throw new Error('Missing imported PPTX content type');
    overrides[part.partPath] = part.contentType;
    if (entries.has(part.partPath)) throw new Error('PPTX imported part already exists: ' + part.partPath);
    if (part.syntax) writeArchiveText(entries, part.partPath, serializeOoxmlXml(part.syntax));
    else if (part.bytes !== undefined) entries.set(part.partPath, Buffer.from(part.bytes, 'base64'));
    else throw new Error('Missing imported part content');
    if (part.relationships.length) updateOoxmlRelationships(entries, part.partPath, {
      upsert: part.relationships, relationshipIdSyntax:'ncname',
    });
  }
  for (const roster of [edit.commentAuthors, edit.modernCommentAuthors]) {
    if (!roster || !('authors' in roster)) continue;
    const { partPath, authors } = roster;
    const document = parseOoxmlXml(readArchiveText(entries, partPath), partPath);
    for (const author of authors) insertBeforeNamedChildren(root(document), cloneOoxmlNode(author), ['extLst']);
    writeArchiveText(entries, partPath, serializeOoxmlXml(document));
  }
  updateOoxmlContentTypes(entries, { overrides });

  const document = parseOoxmlXml(readArchiveText(entries, presentationPart), presentationPart);
  const presentation = root(document);
  const pml = presentation.name.namespaceUri;
  function list(name: string, before: string[]) {
    const current = firstChildInNamespace(presentation, name, pml);
    if (current) return current;
    const created = ooxmlElement(ooxmlName(presentation.name.prefix, name, pml));
    insertBeforeNamedChildren(presentation, created, before);
    return created;
  }
  const declaration = (owner: OoxmlXmlElement, name: string, { id, relationshipId }: { id?:string|number; relationshipId:string }) => {
    const prefix = owner.name.prefix === 'r' ? 'rel' : 'r';
    return ooxmlElement(ooxmlName(owner.name.prefix, name, pml), [
      { name: ooxmlName('xmlns', prefix, OOXML_NAMESPACE.xmlns), value: relationshipAttributes },
      ...(id === undefined ? [] : [{ name: ooxmlName('', 'id', ''), value: String(id) }]),
      { name: ooxmlName(prefix, 'id', relationshipAttributes), value: relationshipId },
    ]);
  }
  if (masters.length) {
    const masterList = list('sldMasterIdLst', ['notesMasterIdLst', 'handoutMasterIdLst', 'sldIdLst', 'sldSz', 'notesSz']);
    for (const item of masters) masterList.children.push(declaration(masterList, 'sldMasterId', item));
  }
  if (edit.notesMaster) {
    const notesMasters = list('notesMasterIdLst', ['handoutMasterIdLst', 'sldIdLst', 'sldSz', 'notesSz']);
    notesMasters.children.push(declaration(notesMasters, 'notesMasterId', edit.notesMaster));
  }
  const slides = declarations.length ? list('sldIdLst', [
    'sldSz', 'notesSz', 'smartTags', 'embeddedFontLst', 'custShowLst',
    'photoAlbum', 'custDataLst', 'kinsoku', 'defaultTextStyle', 'modifyVerifier', 'extLst',
  ]) : undefined;
  if (slides) for (const [index, slide] of declarations.entries()) {
    insertElementAt(slides, 'sldId', position + index, declaration(slides, 'sldId', slide));
  }
  updateOoxmlRelationships(entries, presentationPart, { ...optionalField('upsert', edit.relationships) });
  writeArchiveText(entries, presentationPart, serializeOoxmlXml(document));
}

import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { readArchiveText, writeArchiveText } from '@mokrew/document/opc/opc/package';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import { cloneOoxmlNode, ooxmlElement, ooxmlName, parseOoxmlXml, serializeOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { firstChildInNamespace, insertBeforeNamedChildren, insertElementAt, root } from '../presentation/editorXmlSupport.js';

/** Compile an already allocated native slide import into the presentation's OPC parts. */
export function writePptxImportedSlides(entries: Map<string, Uint8Array>, edit: Record<string, any>) {
  for (const part of edit.parts) {
    if (entries.has(part.partPath)) throw new Error('PPTX imported part already exists: ' + part.partPath);
    if (part.syntax) writeArchiveText(entries, part.partPath, serializeOoxmlXml(part.syntax));
    else entries.set(part.partPath, Buffer.from(part.bytes, 'base64'));
    if (part.relationships.length) updateOoxmlRelationships(entries, part.partPath, {
      upsert: part.relationships, relationshipIdSyntax:'ncname',
    });
  }
  for (const roster of [edit.commentAuthors, edit.modernCommentAuthors]) {
    if (!roster) continue;
    const { partPath, authors } = roster;
    const document = parseOoxmlXml(readArchiveText(entries, partPath), partPath);
    for (const author of authors) insertBeforeNamedChildren(root(document), cloneOoxmlNode(author), ['extLst']);
    writeArchiveText(entries, partPath, serializeOoxmlXml(document));
  }
  updateOoxmlContentTypes(entries, { overrides: Object.fromEntries(edit.parts.map((part: Record<string, any>) => [part.partPath, part.contentType])) });

  const document = parseOoxmlXml(readArchiveText(entries, edit.presentationPart), edit.presentationPart);
  const presentation = root(document);
  const pml = presentation.name.namespaceUri;
  function list(name: string, before: string[]) {
    const current = firstChildInNamespace(presentation, name, pml);
    if (current) return current;
    const created = ooxmlElement(ooxmlName(presentation.name.prefix, name, pml));
    insertBeforeNamedChildren(presentation, created, before);
    return created;
  }
  function declaration(owner: OoxmlXmlElement, name: string, { id, relationshipId }: Record<string, any>) {
    const prefix = owner.name.prefix === 'r' ? 'rel' : 'r';
    return ooxmlElement(ooxmlName(owner.name.prefix, name, pml), [
      { name: ooxmlName('xmlns', prefix, OOXML_NAMESPACE.xmlns), value: edit.relationshipAttributes },
      ...(id === undefined ? [] : [{ name: ooxmlName('', 'id', ''), value: String(id) }]),
      { name: ooxmlName(prefix, 'id', edit.relationshipAttributes), value: relationshipId },
    ]);
  }
  if (edit.masters.length) {
    const masters = list('sldMasterIdLst', ['notesMasterIdLst', 'handoutMasterIdLst', 'sldIdLst', 'sldSz', 'notesSz']);
    for (const item of edit.masters) masters.children.push(declaration(masters, 'sldMasterId', item));
  }
  if (edit.notesMaster) {
    const notesMasters = list('notesMasterIdLst', ['handoutMasterIdLst', 'sldIdLst', 'sldSz', 'notesSz']);
    notesMasters.children.push(declaration(notesMasters, 'notesMasterId', edit.notesMaster));
  }
  const slides = edit.slides.length && list('sldIdLst', [
    'sldSz', 'notesSz', 'smartTags', 'embeddedFontLst', 'custShowLst',
    'photoAlbum', 'custDataLst', 'kinsoku', 'defaultTextStyle', 'modifyVerifier', 'extLst',
  ]);
  for (const [index, slide] of edit.slides.entries()) {
    insertElementAt(slides, 'sldId', edit.position + index, declaration(slides, 'sldId', slide));
  }
  updateOoxmlRelationships(entries, edit.presentationPart, { upsert: edit.relationships });
  writeArchiveText(entries, edit.presentationPart, serializeOoxmlXml(document));
}

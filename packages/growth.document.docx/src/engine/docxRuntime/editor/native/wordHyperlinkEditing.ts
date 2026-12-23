import type { WordAstContext, WordCommand } from '../../wordTypes.js';
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { ooxmlElement, childOoxmlElements, getOoxmlAttribute, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';
import { wordVisibleTextLength } from './wordDocumentEditor.part03.js';
import { createEditableRunNode } from './wordDocumentEditor.part05.js';
import { validatedWordHyperlink } from './wordDocumentEditor.part06.js';
import { ensureNamespace, ensurePartRelationship, isWord, partRelationshipById, removePartRelationship, visit, wordName, wordRelationshipNamespace } from './wordDocumentEditor.part09.js';

export function writeWordHyperlink(context: WordAstContext, paragraph: OoxmlXmlElement, command: WordCommand<'word.setHyperlinkTarget'>) {
  if (!Number.isSafeInteger(command.offset) || command.offset < 0 || typeof command.expectedHref !== 'string') {
    throw new TypeError('A Word hyperlink must identify its source text and original address');
  }
  let position = 0;
  const hyperlink = childOoxmlElements(paragraph).find(node => {
    const start = position;
    position += wordVisibleTextLength(node);
    return isWord(node, 'hyperlink') && start <= command.offset && command.offset < position;
  });
  const relationship = wordRelationshipNamespace(context);
  const existingId = getOoxmlAttribute(hyperlink, relationship, 'id');
  const anchor = getOoxmlAttribute(hyperlink, context.wordNamespace, 'anchor');
  const existing = existingId && partRelationshipById(context.partChanges, context.partPath, existingId, true);
  const current = (existing as Exclude<typeof existing, "" | false | 0>)?.targetMode === 'External' ? (existing as Exclude<typeof existing, "" | false | 0>)!.target : anchor && '#' + anchor;
  if (!hyperlink || current !== command.expectedHref) throw new Error('The Word hyperlink changed. Select it again.');
  if (command.href === null) {
    paragraph.children.splice(paragraph.children.indexOf(hyperlink), 1, ...hyperlink.children);
  } else {
    const href = validatedWordHyperlink(command.href);
    if (href === current) return;
    const target = createEditableRunNode(context, { text: '', href });
    setOoxmlAttribute(hyperlink, ooxmlName('r', 'id', relationship), getOoxmlAttribute(target, relationship, 'id'));
    setOoxmlAttribute(hyperlink, wordName(context, 'anchor'), getOoxmlAttribute(target, context.wordNamespace, 'anchor'));
    setOoxmlAttribute(hyperlink, wordName(context, 'docLocation'), undefined);
  }
  releaseLink(context,relationship,existingId,existing as Parameters<typeof releaseLink>[3]);
}

function releaseLink(context: WordAstContext,relationship: string,existingId: string | undefined,existing: Record<string, any> | undefined) {
  if (!existingId || !existing?.type.endsWith('/hyperlink')) return;
  let referenced = false;
  visit(context.root, node => { if (getOoxmlAttribute(node, relationship, 'id') === existingId) referenced = true });
  if (!referenced) removePartRelationship(context.partChanges, context.partPath, existingId);
}

export function writePictureLink(context: WordAstContext,properties: OoxmlXmlElement,ns: string,change: Record<string, any>){
  const rel=wordRelationshipNamespace(context);
  const links=childOoxmlElements(properties,ns,'hlinkClick');
  if(links.length>1)throw new Error('The picture has multiple link targets');
  let node=links[0];
  const oldId=node&&getOoxmlAttribute(node,rel,'id');
  const old=oldId&&partRelationshipById(context.partChanges,context.partPath,oldId,true);
  if(node&&(!(old as Exclude<typeof old, "" | false | 0>)?.type.endsWith('/hyperlink')||(old as Exclude<typeof old, "" | false | 0>)!.targetMode!=='External'))throw new Error('This picture action is not an editable link');
  if(change?.expectedHref!==(old as Exclude<typeof old, "" | false | 0>)?.target)throw new Error('The picture link changed. Select the picture again.');
  if(change.href===null){
    if(node)properties.children.splice(properties.children.indexOf(node),1);
  }else{
    const href=validatedWordHyperlink(change.href);
    if(change.tip!==undefined&&(typeof change.tip!=='string'||change.tip.length>255||/[\x00-\x1f]/u.test(change.tip)))
      throw new TypeError('Invalid picture link tip');
    if(change.history!==undefined&&typeof change.history!=='boolean')throw new TypeError('Invalid picture link history');
    const id=ensurePartRelationship(context.partChanges,context.partPath,rel+'/hyperlink',href,'External');
    if(!node){
      node=ooxmlElement(ooxmlName('a','hlinkClick',ns));
      ensureNamespace(node,'a',ns);
      properties.children.unshift(node);
    }
    ensureNamespace(node,'r',rel);
    setOoxmlAttribute(node,ooxmlName('r','id',rel),id);
    if(change.tip!==undefined)setOoxmlAttribute(node,ooxmlName('','tooltip',''),change.tip||undefined);
    if(change.history!==undefined)setOoxmlAttribute(node,ooxmlName('','history',''),change.history?'1':'0');
  }
  releaseLink(context,rel,oldId,old as Parameters<typeof releaseLink>[3]);
}

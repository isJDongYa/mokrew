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
import type { WordAstContext, WordCommand, WordDonor } from '../../wordTypes.js';
import type { OoxmlDraftEntries, OoxmlXmlDocument, OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { wordAttributePrefix, ensureIgnorableNamespace, setNativeParagraphId } from './wordAttributeNames.js';
import { reidentifyWordDrawing, remapCopiedDrawingExtensions } from './wordNativeVersions.js';
import { checkWordReferenceCycle } from '../wordLinkedEdits.js';
import { newWordPart } from '../../ast/wordNodes.js';
import {posix} from 'node:path';
import {createHash} from 'node:crypto';
import {isDeepStrictEqual} from 'node:util';
import {parseInkMl} from '@mokrew/document/opc/ooxml/ink-ml';
import {readOoxmlArchive} from '@mokrew/document/opc/opc/package';
import {resolveOoxmlInternalRelationshipTarget} from '@mokrew/document/opc/ooxml/packageModel';
import {OOXML_NAMESPACE, ooxmlName, childOoxmlElements, cloneOoxmlNode, getOoxmlAttribute, setOoxmlAttribute} from '@mokrew/document/opc/ooxml/index';
import {docxStage} from '../../diagnostics.js';
import {parseDocxDocumentAst} from '../../parser/document.js';
import {findRelatedWordPart} from './wordDocumentEditor.part03.js';
import {requireParagraph} from './wordDocumentEditor.part04.js';
import {nextNumericId} from './wordDocumentEditor.part05.js';
import {descendantElementsByLocalName, directWordChild, ensureContentTypeOverride, ensurePartRelationship, isWord,
  randomWordId, uniquePartPath, wordAttribute, wordElement, wordName, wordRelationshipNamespace, wordValElement} from './wordDocumentEditor.part09.js';

const styleRefs=new Set(['pStyle','rStyle','tblStyle','basedOn','next','link','styleLink','numStyleLink']);
const unsupported=new Set(['altChunk','object','subDoc','footnoteReference','endnoteReference','commentReference',
  'commentRangeStart','commentRangeEnd','dataBinding','permStart','permEnd','ins','del','moveFrom','moveTo']);
const xmlns='http://www.w3.org/2000/xmlns/';
function rootOf(doc: OoxmlXmlDocument | undefined) {
  const root=doc && childOoxmlElements(doc)[0];
  if (!root) throw new Error('Missing DOCX part root');
  return root;
}
type ImportedPart = {
  source: string; original: OoxmlXmlElement; target: string; tree: OoxmlXmlDocument; destination: OoxmlXmlElement;
};
const children=(parent: OoxmlXmlElement | undefined,kind: string)=>parent?childOoxmlElements(parent).filter(node=>isWord(node,kind)):[];
// Decode only the supplied document here. Destination edits always use its current draft.
const digest=(bytes: Uint8Array)=>createHash('sha256').update(bytes).digest('hex');
function readDonor(base64: string,cache: Map<string, WordDonor>,expected: string|undefined): WordDonor {
  const bytes=Buffer.from(base64,'base64');
  const key=digest(bytes);
  if (expected!==undefined && expected!==key) throw new Error('源文件版本已变化，请重新选择文件');
  const cached=cache?.get(key);
  if (cached) return cached;
  docxStage('external-source-start');
  try {
    const archive=readOoxmlArchive(bytes);
    const ast=parseDocxDocumentAst(archive,'import.docx');
    const donor={archive,ast,key};
    if (cache) {
      cache.clear();
      cache.set(key,donor);
    }
    return donor;
  } finally {
    docxStage('external-source-end');
  }
}
function clone(node: OoxmlXmlElement,owner: OoxmlXmlElement) {
  return inherit(cloneOoxmlNode(node),owner);
}

function inherit(copy: OoxmlXmlElement,owner: OoxmlXmlElement) {
  for (const attr of owner.attributes) if (attr.name.namespaceUri===xmlns&&
      !copy.attributes.some(a=>a.name.namespaceUri===xmlns&&a.name.localName===attr.name.localName)) copy.attributes.push({...attr});
  // A prefix declared ignorable on the donor's root still scopes a picture
  // extension after importing into a document with a different root.
  const mc=OOXML_NAMESPACE.markupCompatibility;
  const inherited=getOoxmlAttribute(owner,mc,'Ignorable');
  for (const prefix of inherited?.split(/\s+/u)??[]) {
    const uri=getOoxmlAttribute(owner,xmlns,prefix);
    if (uri && uri===getOoxmlAttribute(copy,xmlns,prefix)) ensureIgnorableNamespace(copy,prefix,uri);
  }
  return copy;
}

// Resolve references in the source package and allocate new identities in the destination, including nested style dependencies.
export function insertWordDocument(entries: OoxmlDraftEntries,dest: string,context: WordAstContext,command: WordCommand<'word.insertDocumentContent' | 'word.appendPages'>) {
  if (typeof command.base64!=='string'||command.base64.length>Math.ceil(20*1024*1024/3)*4) throw new Error('DOCX file exceeds 20 MiB');
  const {archive,ast,key}=readDonor(command.base64,context.partChanges.importCache,command.sourceSha256);
  checkWordReferenceCycle(ast,command.destination,command.sourceAddress ?? command.sourceName);
  const append=command.kind==='word.appendPages';
  const styleKey=key.slice(0,20);
  const stagedStyles: OoxmlXmlElement[]=[];
  const pkg=ast.container;
  const relationships=new Map(pkg.relationshipSets.map(set=>[set.sourcePart,set.relationships]));
  const donorParts=new Map(ast.xmlParts.map(part=>[part.path,part.tree]));
  const src=pkg.documentPart, root=rootOf(ast.mainPart.tree);
  if (root.name.namespaceUri!==context.wordNamespace||pkg.identity!=='document') throw new Error('请选择与当前格式一致的 DOCX 文件');
  const body=directWordChild(root,'body');
  if (!body) throw new Error('Missing DOCX body');
  const blocks=childOoxmlElements(body).filter(node=>!isWord(node,'sectPr'));
  if (!blocks.length) throw new Error('该文档没有可插入的正文');
  const ns=context.wordNamespace, rel=wordRelationshipNamespace(context), draft=context.partChanges;
  // Added section boundaries need qualified attributes even if the host
  // uses a default namespace for all Word elements.
  if (append && !context.root.name.prefix) {
    context={...context,wordPrefix:wordAttributePrefix(context)};
  }
  const read=(node: OoxmlXmlElement | undefined,key: string)=>node&&getOoxmlAttribute(node,ns,key);
  const write=(node: OoxmlXmlElement,key: string,value: string)=>setOoxmlAttribute(node,wordName(context,key),String(value));
  const token=randomWordId();
  const parts=new Map<string,ImportedPart>();
  function part(name: string) {
    const existing=parts.get(name);
    if (existing) return existing;
    const pattern=new RegExp('/'+name+'$','u');
    const source=relationships.get(src)?.find(item=>item.targetMode==='Internal'&&pattern.test(item.type))?.resolvedTarget;
    if (!source||!archive.has(source)) return;
    if (!donorParts.has(source)) throw new Error('无法读取插入文档的部件 '+source);
    const target=findRelatedWordPart(draft,dest,pattern)??uniquePartPath(entries,posix.dirname(dest),name+'.xml');
    const tree=draft.has(target)?draft.read(target):newWordPart(ns,name);
    if (!draft.has(target)) {
      ensurePartRelationship(draft,dest,rel+'/'+name,posix.relative(posix.dirname(dest),target),undefined);
      ensureContentTypeOverride(draft,'/'+target,'application/vnd.openxmlformats-officedocument.wordprocessingml.'+name+'+xml');
    }
    const item={source,original:rootOf(donorParts.get(source)),target,tree,destination:rootOf(tree)};
    parts.set(name,item);
    return item;
  }
  const styleIds=new Map<string,string>(),numIds=new Map<string,string>(),abstractIds=new Map<string,string>();
  const relationIds=new Map<string,string>(),bookmarkIds=new Map<string|undefined,string>(),names=new Map<string,string>();
  const used=(node: string,key: string)=>new Set(descendantElementsByLocalName(context.root,node).map(el=>getOoxmlAttribute(el,node==='docPr'?'':ns,key)));
  const controlIds=new Set(descendantElementsByLocalName(context.root,'sdtPr')
    .map(pr=>read(directWordChild(pr,'id'),'val')).filter(Boolean));
  let controlNumber=1;
  const drawingIds=used('docPr','id'), bookmarks=used('bookmarkStart','id');
  function style(old: string) {
    if (!old||styleIds.has(old)) return styleIds.get(old)??old;
    const styles=part('styles');
    const def=children(styles?.original,'style').find(s=>read(s,'styleId')===old);
    if (!def || !styles) return old;
    const id='Import'+styleKey+'_'+styleIds.size;
    styleIds.set(old,id);
    const copy=clone(def,styles.original);
    write(copy,'styleId',id);
    const name=directWordChild(copy,'name');
    if (name) write(name,'val',(read(name,'val')||old).slice(0,215)+' · '+styleKey.slice(0,8));
    copy.attributes=copy.attributes.filter(a=>a.name.localName!=='default');
    walk(copy,styles.source,styles.target);
    stagedStyles.push(copy);
    return id;
  }
  const pictureBullets=new Map<string|undefined,string>();
  function pictureBullet(old: string | undefined) {
    const prior = pictureBullets.get(old);
    if (prior) return prior;
    const numbering=part('numbering');
    const def=children(numbering?.original,'numPicBullet').find(n=>read(n,'numPicBulletId')===old);
    if (!def || !numbering) throw new Error('找不到图片项目符号');
    const used=new Set([...pictureBullets.values(),...children(numbering.destination,'numPicBullet').map(n=>read(n,'numPicBulletId'))]);
    const id=nextNumericId(used,1);
    pictureBullets.set(old,id);
    const copy=clone(def,numbering.original);
    write(copy,'numPicBulletId',id);
    walk(copy,numbering.source,numbering.target);
    for (const shape of descendantElementsByLocalName(copy,'shape')) {
      const key=shape.attributes.find(a=>a.name.localName==='id');
      if (key) key.value='bullet'+token+'_'+id;
    }
    numbering.destination.children.unshift(copy);
    return id;
  }
  function list(old: string | undefined,abstract: boolean) {
    if (old === undefined) throw new Error('Missing DOCX list id');
    if (!old||!abstract&&old==='0') return old;
    const map=abstract?abstractIds:numIds;
    const prior = map.get(old);
    if (prior) return prior;
    const numbering=part('numbering');
    const type=abstract?'abstractNum':'num',key=type+'Id';
    const def=children(numbering?.original,type).find(n=>read(n,key)===old);
    if (!def || !numbering) throw new Error('找不到原文档中的编号定义');
    const allocated=new Set([...map.values(),...children(numbering.destination,type).map(n=>read(n,key))]);
    const id=nextNumericId(allocated,1);
    map.set(old,id);
    const copy=clone(def,numbering.original);
    write(copy,key,id);
    const nsid=directWordChild(copy,'nsid');
    if (nsid) write(nsid,'val',randomWordId());
    walk(copy,numbering.source,numbering.target);
    const all=numbering.destination.children;
    const next=all.findIndex(n=>n.kind==='element'&&(abstract&&isWord(n,'num')||isWord(n,'numIdMacAtCleanup')));
    all.splice(next<0?all.length:next,0,copy);
    return id;
  }
  const noteIds=new Map<string,string>();
  function note(kind: string,old: string | undefined) {
    if (old === undefined) throw new Error('Missing DOCX note id');
    const key=kind+'#'+old;
    const prior = noteIds.get(key);
    if (prior) return prior;
    const notes=part(kind+'s');
    const def=children(notes?.original,kind).find(n=>read(n,'id')===old);
    if(!def || !notes)throw new Error('原稿中的注释引用已失效。');
    if(!children(notes.destination,kind).length){
      for(const n of children(notes.original,kind))if(['separator','continuationSeparator','continuationNotice'].includes(read(n,'type') ?? ''))
        notes.destination.children.push(clone(n,notes.original));
    }
    const ids=new Set(children(notes.destination,kind).map(n=>read(n,'id')));
    const id=nextNumericId(ids,1);
    noteIds.set(key,id);
    const copy=clone(def,notes.original);
    write(copy,'id',id);
    walk(copy,notes.source,notes.target);
    notes.destination.children.push(copy);
    return id;
  }
  function story(kind: string,source?: string) {
    const file=uniquePartPath(entries,posix.dirname(dest),kind+'1.xml');
    const tree=source&&donorParts.get(source);
    if(source&&!tree)throw new Error('原稿中的页眉或页脚无法读取。');
    const copy=tree?cloneOoxmlNode(tree):newWordPart(ns,kind==='header'?'hdr':'ftr','w',true);
    if(source)walk(rootOf(copy),source,file);
    draft.write(file,copy);
    ensureContentTypeOverride(draft,'/'+file,'application/vnd.openxmlformats-officedocument.wordprocessingml.'+kind+'+xml');
    return posix.relative(posix.dirname(dest),file);
  }
  function relationship(owner: string,target: string,old: string,node: OoxmlXmlElement,attribute: string) {
    const ink=node.name.namespaceUri===OOXML_NAMESPACE.word2010 && node.name.localName==='contentPart' && attribute==='id';
    const key=owner+'#'+old+(ink?'#ink':'');
    const prior = relationIds.get(key);
    if (prior) return prior;
    const relation=relationships.get(owner)?.find(item=>item.id===old);
    let address: string;
    if(append && relation?.targetMode==='Internal' && (relation.type===rel+'/header'||relation.type===rel+'/footer')){
      address=story(relation.type.slice(rel.length+1),relation.resolvedTarget);
    } else if (ink) {
      const media=relation?.type===rel+'/customXml' && relation.targetMode!=='External' && relation.resolvedTarget;
      const mime=media && pkg.parts.find(p=>p.path===media)?.contentType;
      const data=media && donorParts.get(media);
      if (!media || !data || !mime || mime.split(';')[0]?.trim().toLowerCase()!=='application/inkml+xml' || relationships.get(media)?.length || !parseInkMl(data,media))
        throw new Error('原稿墨迹部件关系无效或包含无法复制的关联数据');
      const file=uniquePartPath(entries,'customXml','ink-'+randomWordId()+'.xml');
      draft.write(file,cloneOoxmlNode(data));
      ensureContentTypeOverride(draft,'/'+file,mime);
      address=posix.relative(posix.dirname(target),file);
    } else if (relation?.type===rel+'/image'&&relation.targetMode!=='External') {
      const media=resolveOoxmlInternalRelationshipTarget(owner,relation.target);
      const mime=pkg.parts.find(p=>p.path===media)?.contentType;
      if (!mime?.startsWith('image/')||!archive.has(media)) throw new Error('原稿图片关系不完整');
      const bytes=archive.get(media), folder=posix.join(posix.dirname(dest),'media');
      if (!bytes) throw new Error('原稿图片关系不完整');
      const basename='import-'+digest(bytes).slice(0,32)+posix.extname(media);
      let file=posix.join(folder,basename);
      const existing = entries.get(file);
      if (!existing || !Buffer.from(bytes).equals(existing)) {
        file=uniquePartPath(entries,folder,basename);
        entries.set(file,bytes);
        ensureContentTypeOverride(draft,'/'+file,mime);
      }
      address=posix.relative(posix.dirname(target),file);
    } else if (relation?.type===rel+'/hyperlink'&&relation.targetMode==='External') address=relation.target;
    else throw new Error('正文含有暂不支持的关联部件，可改为插入附件');
    const id=ensurePartRelationship(draft,target,relation.type,address,relation.targetMode);
    relationIds.set(key,id);
    return id;
  }
  const paragraphIds=new Set<string | undefined>(descendantElementsByLocalName(context.root,'p')
    .map(p=>getOoxmlAttribute(p,OOXML_NAMESPACE.word2010,'paraId')));
  const ancestors=[context.root,context.body];
  function walk(node: OoxmlXmlElement,owner: string,target: string) {
    const kind=node.name.localName;
    if (node.name.namespaceUri===ns) {
      if(append && ['footnoteReference','endnoteReference'].includes(kind)){
        write(node,'id',note(kind.slice(0,-'Reference'.length),read(node,'id')));
      } else if (unsupported.has(kind)) throw new Error('原稿含有修订、注释或嵌入部件，请先处理这些内容或插入附件');
      const value=read(node,'val');
      if (styleRefs.has(kind) && value) write(node,'val',style(value));
      if (kind==='lvlPicBulletId') write(node,'val',pictureBullet(read(node,'val')));
      if (kind==='numId'||kind==='abstractNumId') write(node,'val',list(read(node,'val'),kind==='abstractNumId'));
      if (kind==='sdtPr') {
        const id=directWordChild(node,'id');
        const previous=read(id,'val');
        if (previous && !controlIds.has(previous)) controlIds.add(previous);
        else if (id) {
          const key=nextNumericId(controlIds,controlNumber);
          controlIds.add(key);
          controlNumber=Number(key)+1;
          write(id,'val',key);
        }
      }
      if (kind==='bookmarkStart'||kind==='bookmarkEnd') {
        const id=read(node,'id');
        let next=bookmarkIds.get(id);
        if (next === undefined) {
          next=nextNumericId(bookmarks,0);
          bookmarks.add(next);
          bookmarkIds.set(id,next);
        }
        write(node,'id',next);
        const name=read(node,'name');
        const mapped=name && names.get(name);
        if (kind==='bookmarkStart' && mapped !== undefined) write(node,'name',mapped);
      }
      if (kind==='hyperlink') {
        const anchor=read(node,'anchor');
        const mapped=anchor && names.get(anchor);
        if (mapped !== undefined) write(node,'anchor',mapped);
      }
      if (!append && kind==='pPr') node.children=node.children.filter(child=>child.kind!=='element'||!isWord(child,'sectPr'));
    }
    for (const attr of node.attributes) {
      if (attr.name.namespaceUri===rel) attr.value=relationship(owner,target,attr.value,node,attr.name.localName);
      if (node.name.localName==='docPr'&&attr.name.localName==='id') {
        attr.value=nextNumericId(drawingIds,1);drawingIds.add(attr.value);
      }
      if (attr.name.namespaceUri===OOXML_NAMESPACE.word2010&&['paraId','textId'].includes(attr.name.localName)) attr.value=randomWordId();
    }
    reidentifyWordDrawing(node);
    // A paragraph without a native ID used to reuse its ordinal in the source
    // and collide with a stabilized destination paragraph after insertion.
    if (owner===src && isWord(node,'p')) {
      let id=randomWordId();
      while (paragraphIds.has(id)) id=randomWordId();
      paragraphIds.add(id);
      setOoxmlAttribute(node,ooxmlName('mkid','id',OOXML_NAMESPACE.mokrewWordIdentifiers),undefined);
      setNativeParagraphId(node,id,ancestors);
    }
    ancestors.push(node);
    for (const child of childOoxmlElements(node)) walk(child,owner,target);
    ancestors.pop();
  }
  const existingNames=used('bookmarkStart','name');
  for (const start of descendantElementsByLocalName(body,'bookmarkStart')) {
    const name=read(start,'name');
    if (name !== undefined) names.set(name,existingNames.has(name)?'_Import'+token+'_'+names.size:name);
  }
  // The body itself is not copied, but its bindings still scope each block.
  const sourceScope=inherit({...body,attributes:body.attributes.map(a=>({...a})),children:[]},root);
  const imported=blocks.map(block=>{
    const copy=clone(block,sourceScope);
    walk(copy,src,dest);
    return copy;
  });
  if(append) {
    const last=directWordChild(body,'sectPr');
    const section=last?clone(last,sourceScope):wordElement(context,'sectPr');
    walk(section,src,dest);
    imported.push(section);
  }
  remapCopiedDrawingExtensions(imported);
  if (stagedStyles.length) {
    const styles=parts.get('styles');
    if (!styles) throw new Error('Missing imported DOCX styles');
    const {destination}=styles;
    const existing=new Map(children(destination,'style').map(s=>[read(s,'styleId'),s]));
    const collided=stagedStyles.some(style=>{
      const prior=existing.get(read(style,'styleId'));
      return prior && !isDeepStrictEqual(prior,style);
    });
    // The user may have customized an imported base style. Never overwrite
    // it or attach fresh text to a dependency graph with a changed meaning.
    if (collided) {
      const renamed=new Map<string|undefined,string>();
      for (const style of stagedStyles) {
        const old=read(style,'styleId');
        let id=old+'_'+token;
        while (existing.has(id)) id+='_';
        renamed.set(old,id);
        write(style,'styleId',id);
      }
      function remap(node: OoxmlXmlElement) {
        if (node.name.namespaceUri===ns && styleRefs.has(node.name.localName)) {
          const next=renamed.get(read(node,'val'));
          if (next) write(node,'val',next);
        }
        for (const child of childOoxmlElements(node)) remap(child);
      }
      for (const item of [...imported,...stagedStyles]) remap(item);
    }
    const missing=stagedStyles.filter(style=>!existing.has(read(style,'styleId')));
    if (missing.length) destination.children.push(...missing);
    else parts.delete('styles');
  }
  for (const {target,tree} of parts.values()) draft.write(target,tree);
  if(append){
    const end=directWordChild(context.body,'sectPr')??wordElement(context,'sectPr');
    const prior=childOoxmlElements(context.body).filter(n=>!isWord(n,'sectPr')).at(-1);
    const destination=context.body.children.filter(n=>n!==end);
    if(prior && isWord(prior,'p')&&!children(directWordChild(prior,'pPr'),'sectPr').length){
      let props=directWordChild(prior,'pPr');
      if(!props){props=wordElement(context,'pPr');prior.children.unshift(props)}
      props.children.push(end);
    }else destination.push(wordElement(context,'p',[],[wordElement(context,'pPr',[],[end])]));
    const sections=imported.flatMap(n=>isWord(n,'sectPr')?[n]:descendantElementsByLocalName(n,'sectPr'));
    const first=itemAt(sections, 0);
    const type=directWordChild(first,'type');
    if(type)write(type,'val','nextPage');
    else {
      const at=first.children.findIndex(n=>n.kind==='element'&&!['headerReference','footerReference','footnotePr','endnotePr'].includes(n.name.localName));
      first.children.splice(at<0?first.children.length:at,0,wordValElement(context,'type','nextPage'));
    }
    // Do not carry the preceding document's page stories into a document
    // which never declared them. Later sections may still inherit these.
    for(const kind of ['header','footer']){
      const role=kind+'Reference';
      const earlier=new Set(descendantElementsByLocalName({...context.body,children:destination},role).map(n=>read(n,'type')));
      for(const ref of children(first,role))earlier.delete(read(ref,'type'));
      if(!earlier.size)continue;
      const id=ensurePartRelationship(draft,dest,rel+'/'+kind,story(kind),undefined);
      for(const value of earlier){
        if (value === undefined) continue;
        const reference=wordElement(context,role,[wordAttribute(context,'type',value)]);
        setOoxmlAttribute(reference,ooxmlName('r','id',rel),id);
        first.children.unshift(reference);
      }
    }
    context.body.children=[...destination,...imported];
    return;
  }
  const anchor=command.afterParagraphId?requireParagraph(context,command.afterParagraphId):directWordChild(context.body,'sectPr');
  const index=anchor?context.body.children.indexOf(anchor):context.body.children.length;
  if (index<0) throw new Error('请选择正文段落');
  context.body.children.splice(index+Number(!!command.afterParagraphId),0,...imported);
}

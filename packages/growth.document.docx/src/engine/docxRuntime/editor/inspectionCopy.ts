import { OOXML_NAMESPACE as ns, visitOoxmlElements, updateOoxmlContentTypes, updateOoxmlRelationships,
  type OoxmlPartDrafts } from '@mokrew/document/opc/ooxml/index';
import { scanWordParagraphFields, wordFieldText, wordFieldValue } from '../wordFieldNodes.js';
import { createDocxXmlPartDraft, changedDocxXmlPart, type DocxXmlPart } from '../ast/xmlPart.js';
import { DocxPartStore } from '../opc/partStore.js';

type Name={localName:string;namespaceUri:string};
type Element={kind:'element';name:Name;attributes:{name:Name;value:string}[];children:Node[]};
type Node=Element|{kind:'text'|'cdata'|'comment'|'processing-instruction';value?:string};
type Link={id:string;type:string;targetMode:string;resolvedTarget?:string};
type RecordPart={sourcePart?:string;relationshipPart:string;relationships:readonly Link[]};
type Author={author?:string;initials?:string;presence?:unknown};
type Block={runs?:{hidden?:boolean;text?:string}[];rows?:{cells:{blocks:Block[]}[]}[]};
type Source={
  mainPart:DocxXmlPart;xmlParts:readonly DocxXmlPart[];
  container:{propertyParts:Record<string,string>;parts:{path:string;contentType:string}[];relationshipSets:RecordPart[]};
  word:{comments:Author[];revisions:Author[];people?:{records:Author[]};blocks:Block[];
    fields:{instruction:string}[];databaseFields?:unknown[];commentTasks?:unknown[]};
};
const reviewPart=/^application\/vnd\.(?:openxmlformats-officedocument\.wordprocessingml\.(?:comments(?:Extended|Extensible|Ids)?|people)|ms-office\.documenttasks)\+xml$/iu;
const propertyPart=/^application\/vnd\.openxmlformats-(?:package\.core-properties|officedocument\.(?:extended|custom)-properties)\+xml$/iu;
const linked=/^(?:INCLUDETEXT|INCLUDEPICTURE|LINK|HYPERLINK|RD|DATABASE|DDE|DDEAUTO|IMPORT|INCLUDE)(?:\s|$)/iu;
const isWord=(e:Element,key?:string)=>(e.name.namespaceUri===ns.wordprocessingml ||
  e.name.namespaceUri===ns.strictWordprocessingml)&&(!key||e.name.localName===key);
const address=(e:Element)=>e.attributes.find(a=>a.name.localName==='id' &&
  (a.name.namespaceUri===ns.relationshipAttributes||a.name.namespaceUri===ns.strictRelationshipAttributes))?.value;
function hidden(e:Element){
  return isWord(e,'r') && e.children.some(pr=>pr.kind==='element'&&isWord(pr,'rPr')&&
    pr.children.some(item=>item.kind==='element'&&(isWord(item,'vanish')||isWord(item,'webHidden'))&&
      !/^(?:0|false|off)$/iu.test(wordFieldValue(item,'val')??'')));
}

function selectedParts(source:Source){
  const {propertyParts,parts,relationshipSets}=source.container;
  const metadata=new Set(parts.filter(p=>propertyPart.test(p.contentType)).map(p=>p.path));
  for(const path of Object.values(propertyParts))if(path)metadata.add(path);
  for(const set of relationshipSets)if(!set.sourcePart)for(const rel of set.relationships)
    if(rel.type===ns.relationships+'/metadata/thumbnail'&&rel.resolvedTarget)metadata.add(rel.resolvedTarget);
  const review=new Set(parts.filter(p=>reviewPart.test(p.contentType)).map(p=>p.path));
  return {metadata,review};
}

function countHidden(blocks:Block[]):number{
  let count=0;
  for(const b of blocks){
    for(const r of b.runs??[])if(r.hidden&&r.text)count++;
    for(const row of b.rows??[])for(const c of row.cells)count+=countHidden(c.blocks);
  }
  return count;
}

export function inspectionScope(source:Source){
  const {word,container}=source;
  const {metadata,review}=selectedParts(source);
  const links=container.relationshipSets.flatMap(s=>s.relationships.filter(r=>r.targetMode==='External'));
  let hiddenRuns=0,anchors=0,variables=0;
  for(const part of source.xmlParts)visitOoxmlElements(part.tree,(item:Element)=>{
    if(hidden(item))hiddenRuns++;
    if(isWord(item,'docVar'))variables++;
    if(isWord(item)&&/^comment(?:Reference|RangeStart|RangeEnd)$/u.test(item.name.localName))anchors++;
  });
  const authors=new Set([...word.comments,...word.revisions,...word.people?.records??[]].map(a=>a.author).filter(Boolean));
  return {reviewers:authors.size,reviewParts:review.size,anchors,hiddenRuns:Math.max(hiddenRuns,countHidden(word.blocks)),
    variables,metadata:[...metadata],external:links.length,
    linkedFields:word.fields.filter(f=>linked.test(f.instruction.trim())).length+(word.databaseFields?.length??0)};
}

const incomplete=()=>new Error('仍有需要检查的记录，未生成副本。请核对隐藏内容、审阅记录和外部引用。');

export function checkInspectionCopy(source:Source,cold:Source,clean:boolean){
  const {word}=cold;
  if(clean)for(const part of cold.xmlParts)visitOoxmlElements(part.tree,(e:Element)=>{
    if(!isWord(e))return;
    const key=e.name.localName;
    if(wordFieldValue(e,'author')!==undefined||/^(?:delText|delInstrText|comment|docVar)$/u.test(key))throw incomplete();
    if(key==='instrText'&&linked.test(wordFieldText(e).trim()))throw incomplete();
    if(key==='fldSimple'&&linked.test(wordFieldValue(e,'instr')?.trim()??''))throw incomplete();
  });
  if(clean){
    const scope=inspectionScope(cold);
    if(scope.reviewers||scope.anchors||scope.reviewParts||scope.hiddenRuns||scope.metadata.length||scope.external||
        scope.linkedFields||scope.variables||word.comments.length||word.revisions.length||word.commentTasks?.length)throw incomplete();
    return;
  }
  const original=source.word;
  const rows=(w:Source['word'])=>[...w.comments,...w.revisions,...w.people?.records??[]];
  const before=rows(original),after=rows(word);
  if(original.comments.length!==word.comments.length||original.revisions.length!==word.revisions.length||
      before.length!==after.length||after.some(item=>item.initials||item.presence||!/^Reviewer [1-9]\d*$/u.test(item.author??'')))throw incomplete();
  const aliases=new Map<string,string>();
  for(const [i,item] of before.entries()){
    const id=item.author??'',name=after[i]!.author!;
    if(aliases.has(id)&&aliases.get(id)!==name)throw incomplete();
    aliases.set(id,name);
  }
  if(new Set(aliases.values()).size!==aliases.size)throw incomplete();
}

// Use the native field boundaries. Flatten only the selected instructions,
// leaving the actual cached runs, formatting and drawings in place.
function cleanStory(tree:DocxXmlPart['tree'],links:Set<string>){
  const remove=new Set<object>(),unwrap=new Set<object>();
  visitOoxmlElements(tree,(e:Element)=>{
    if(isWord(e,'p')){
      for(const field of scanWordParagraphFields(e).fields){
        if(field.kind==='simple'){
          if(linked.test(wordFieldValue(field.field,'instr')?.trim()??''))unwrap.add(field.field);
          continue;
        }
        const code=field.instructionParts.map(i=>i.kind==='element'?wordFieldText(i):'').join('');
        if(!linked.test(code.trim()))continue;
        if(field.preserveReason||field.hiddenByParent||field.instructionParts.some(i=>i.kind!=='element'))throw incomplete();
        remove.add(field.begin).add(field.end);
        if(field.separate)remove.add(field.separate);
        for(const text of field.instructionParts)remove.add(text);
      }
    }
    if(isWord(e)){
      if(hidden(e)){
        if(e.children.some(n=>n.kind==='element'&&(!isWord(n)||!/^(?:rPr|t|tab|br|cr)$/u.test(n.name.localName))))throw incomplete();
        remove.add(e);
      }
      if(/^(?:commentReference|commentRangeStart|commentRangeEnd|docVars)$/u.test(e.name.localName))remove.add(e);
      if(isWord(e,'hyperlink')&&links.has(address(e)??''))unwrap.add(e);
    }
    if((e.name.namespaceUri===ns.drawingml||e.name.namespaceUri===ns.strictDrawingml)&&
        /^hlink(?:Click|Hover)$/u.test(e.name.localName)&&links.has(address(e)??''))remove.add(e);
  });
  const clean=(parent:{children:Node[]})=>{
    const children:Node[]=[];
    for(const n of parent.children){
      if(n.kind!=='element'){children.push(n);continue}
      if(remove.has(n))continue;
      clean(n);
      if(unwrap.has(n))children.push(...n.children);
      else{
        if(links.has(address(n)??''))throw incomplete();
        children.push(n);
      }
    }
    parent.children=children;
  };
  if(remove.size||unwrap.size||links.size)clean(tree);
  return !!(remove.size||unwrap.size);
}

export function cleanInspectionParts(source:Source,input:ReadonlyMap<string,Uint8Array>,signal?:AbortSignal){
  const entries=input instanceof DocxPartStore?input.fork():new Map(input);
  const parts=new Map(source.xmlParts.map(p=>[p.path,p]));
  const {metadata,review}=selectedParts(source);
  const drop=new Set([...metadata,...review]);
  if(drop.has(source.mainPart.path))throw incomplete();
  for(const part of source.container.parts)if(metadata.has(part.path)&&
      !propertyPart.test(part.contentType)&&!/^image\//iu.test(part.contentType))throw incomplete();
  const drafts:OoxmlPartDrafts={
    has:path=>parts.has(path)||entries.has(path),
    keys:()=>new Set([...parts.keys(),...entries.keys()]),
    read(path){
      const part=parts.get(path);
      if(!part)throw incomplete();
      return createDocxXmlPartDraft(part).tree;
    },
    write(path,tree){parts.set(path,changedDocxXmlPart(path,tree))},
  };
  const byOwner=new Map<string,Set<string>>();
  for(const set of source.container.relationshipSets){
    signal?.throwIfAborted();
    if(set.sourcePart&&drop.has(set.sourcePart)){
      // Do not leave an unreferenced picture or attachment from a review.
      if(set.relationships.some(r=>r.targetMode==='Internal'))throw incomplete();
      drop.add(set.relationshipPart);
      continue;
    }
    const removeIds:string[]=[];
    for(const r of set.relationships){
      if(r.targetMode==='External'){
        if(!set.sourcePart||!parts.has(set.sourcePart)||![
          ns.relationshipAttributes+'/hyperlink',ns.strictRelationshipAttributes+'/hyperlink',
        ].includes(r.type))throw incomplete();
        const links=byOwner.get(set.sourcePart)??new Set<string>();
        links.add(r.id);
        byOwner.set(set.sourcePart,links);
      }else if(!r.resolvedTarget||!drop.has(r.resolvedTarget))continue;
      else if(!/\/(?:comments(?:Extended|Extensible|Ids)?|people|documenttasks|core-properties|extended-properties|custom-properties|thumbnail)$/iu.test(r.type))throw incomplete();
      removeIds.push(r.id);
    }
    if(removeIds.length)updateOoxmlRelationships(entries,set.sourcePart,{removeIds},drafts);
  }
  for(const path of drop){
    parts.delete(path);
    entries.delete(path);
  }
  if(drop.size)updateOoxmlContentTypes(entries,{cleanupOrphans:true},drafts);
  for(const part of parts.values()){
    signal?.throwIfAborted();
    const links=byOwner.get(part.path);
    let relevant=!!links;
    if(!relevant)visitOoxmlElements(part.tree,(e:Element)=>{
      if(isWord(e)&&/^(?:p|docVars)$/u.test(e.name.localName))relevant=true;
    });
    if(!relevant)continue;
    const draft=createDocxXmlPartDraft(part);
    if(cleanStory(draft.tree,links??new Set()))parts.set(part.path,draft.commit());
  }
  return {entries,parts:[...parts.values()]};
}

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
// WML roots are checked in complete, self-contained packages. D133 supplies
// the unchanged package-level relationships and media-free document shell.
import assert from 'node:assert/strict';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';
import {main} from './docx-edition-inputs.mjs';

const content='application/vnd.openxmlformats-officedocument.wordprocessingml.';
const pkg='http://schemas.openxmlformats.org/package/2006/relationships';
const roots=[
  [1,'comments','comments'],[2,'document','officeDocument'],[3,'endnotes','endnotes'],[5,'footnotes','footnotes'],
  [6,'ftr','footer'],[7,'glossaryDocument','glossaryDocument','document.glossary'],[8,'hdr','header'],
  [10,'recipients','mailMergeRecipientData'],[11,'settings','settings'],[12,'styles','styles'],[14,'webSettings','webSettings'],
];
export const paragraph='<w:p><w:r><w:t>North</w:t></w:r></w:p>';
const wrap=(name,body)=>'<w:'+name+'>'+body+'</w:'+name+'>';
const body=wrap('body',paragraph);
export const sample={
  comments:'<w:comment w:id="18" w:author="Author">'+paragraph+'</w:comment>',
  document:body,hdr:paragraph,ftr:paragraph,
  footnotes:'<w:footnote w:id="18">'+paragraph+'</w:footnote>',
  endnotes:'<w:endnote w:id="18">'+paragraph+'</w:endnote>',
  glossaryDocument:wrap('docParts',wrap('docPart',wrap('docPartPr','<w:name w:val="North"/>')+wrap('docPartBody',paragraph))),
  styles:'<w:style w:styleId="Station" w:type="paragraph"><w:name w:val="North"/><w:rPr><w:b/></w:rPr></w:style>',
  settings:'<w:defaultTabStop w:val="760"/>',webSettings:'<w:pixelsPerInch w:val="123"/>',
  recipients:'<w:recipientData><w:active w:val="0"/><w:column w:val="0"/><w:uniqueTag w:val="UDE="/></w:recipientData>',
};
const merge='<w:mailMerge><w:mainDocumentType w:val="formLetters"/><w:dataType w:val="text"/>'+
  '<w:dataSource r:id="data"/><w:odso><w:recipientData r:id="story"/></w:odso></w:mailMerge>';
export const variants=['correct','move','wrong role','wrong MIME','foreign root','wrong root','unlinked'];
export const names=()=>roots.map(([id,name])=>[id,name]);
export function makePackage(source,family,root='document',inner=sample[root],variant='correct',attrs=''){
  const strict=family==='strict',ns=strict?'http://purl.oclc.org/ooxml/':'http://schemas.openxmlformats.org/';
  const w=ns+(strict?'wordprocessingml/main':'wordprocessingml/2006/main');
  const r=ns+(strict?'officeDocument/relationships':'officeDocument/2006/relationships');
  const [,tag,role,mime=role]=roots.find(([,n])=>n===root);
  const parts=unzipSync(source);
  const isDoc=tag==='document',move=variant==='move';
  const file=move?'records/chapter.xml':isDoc?main:'word/'+({glossaryDocument:'glossary/document',recipients:'recipientData',hdr:'header1',ftr:'footer1'}[tag]??tag)+'.xml';
  const xml=(name,fragment,att='')=>'<w:'+name+' xmlns:w="'+w+'" xmlns:r="'+r+'"'+att+'>'+fragment+'</w:'+name+'>';
  const rel=(id,role,target)=>'<Relationship Id="'+id+'" Type="'+r+'/'+role+'" Target="'+target+'"/>';
  const links=body=>strToU8('<Relationships xmlns="'+pkg+'">'+body+'</Relationships>');
  const target=variant==='wrong role'?'urn:misplaced/'+role:r+'/'+role;
  const binding=variant==='unlinked'?'':rel('story',role,'/'+file).replace(r+'/'+role,target);
  parts['_rels/.rels']=links(isDoc?binding:rel('office','officeDocument','/'+main));
  let types=strFromU8(parts['[Content_Types].xml']);
  function add(path,type) {
    types=types.replace('</Types>','<Override PartName="/'+path+'" ContentType="'+type+'"/></Types>');
  }
  if(!isDoc) {
    let contents=paragraph;
    if(tag==='hdr'||tag==='ftr')contents+=wrap('sectPr','<w:'+role+'Reference w:type="default" r:id="story"/>');
    if(tag==='footnotes'||tag==='endnotes')contents+='<w:p><w:r><w:'+role.slice(0,-1)+'Reference w:id="18"/></w:r></w:p>';
    if(tag==='comments')contents+='<w:p><w:commentRangeStart w:id="18"/><w:r><w:t>Target</w:t></w:r>'+
      '<w:commentRangeEnd w:id="18"/><w:r><w:commentReference w:id="18"/></w:r></w:p>';
    if(tag==='styles')contents+='<w:p><w:pPr><w:pStyle w:val="Station"/></w:pPr><w:r><w:t>Label</w:t></w:r></w:p>';
    parts[main]=strToU8(xml('document',wrap('body',contents)));
    parts['word/_rels/document.xml.rels']=links(tag==='recipients'?rel('settings','settings','settings.xml'):binding);
    if(tag==='recipients'){
      parts['word/settings.xml']=strToU8(xml('settings',merge));
      parts['word/_rels/settings.xml.rels']=links(rel('data','mailMergeSource','station.csv')+binding);
      parts['word/station.csv']=strToU8('Station\nP1\nP2\n');
      add('word/settings.xml',content+'settings+xml');add('word/station.csv','text/csv');
    }
    add(file,variant==='wrong MIME'?'application/xml':content+mime+'+xml');
  }else{
    if(move){delete parts[main];types=types.replace('/'+main,'/'+file)}
    if(variant==='wrong MIME')types=types.replace(content+'document.main+xml','application/xml');
  }
  parts['[Content_Types].xml']=strToU8(types);
  const text=xml(variant==='wrong root'?'replacement':tag,inner,attrs);
  parts[file]=strToU8(variant==='foreign root'?text.replace(w,'urn:foreign'):text);
  return {path:file,xml:parts[file],bytes:Buffer.from(zipSync(parts,{level:1,mtime:new Date(2001,0,1)}))};
}

export function snapshot(w,root){
  switch(root){
    case 'document':return [w.documentPart,w.blocks[0].text];
    case 'hdr':case 'ftr':{
      const story=(root==='hdr'?w.sections[0].headers:w.sections[0].footers)[0];
      return story&&[story.partPath,story.blocks[0].text];
    }
    case 'footnotes':case 'endnotes':case 'comments':{
      const story=w[root].find(n=>n.id==='18');return story&&[story.id,story.text];
    }
    case 'glossaryDocument':{const x=w.glossary?.[0];return x&&[x.partPath,x.name]}
    case 'recipients':{const x=w.settings?.mailMerge?.odso?.recipientDataPartPath;return x&&[x,w.mailMergeSource?.excludedRecords]}
    case 'settings':return w.settings&&[w.settings.partPath,w.defaultTabStop,w.trackChanges];
    case 'webSettings':return w.webSettings&&[w.webSettings.partPath,w.webSettings.values.pixelsPerInch];
    case 'styles':return w.styleSheet&&[w.styleSheet.partPath,w.blocks[1].runs[0].bold];
    default:assert.fail(root);
  }
}

export function changeRoot(w,root){
  switch(root){
    case 'comments':return {kind:'word.updateComment',commentId:'18',text:'South'};
    case 'footnotes':case 'endnotes':return {kind:'word.updateNote',noteId:'18',noteType:root.slice(0,-1),text:'South'};
    case 'hdr':case 'ftr':return {kind:'word.setHeaderFooter',sectionId:w.sections[0].id,story:root==='hdr'?'header':'footer',type:'default',text:'South'};
    case 'settings':return {kind:'word.setTrackChanges',enabled:true};
    case 'styles':return {kind:'word.updateStyle',styleId:'Station',runFormat:{bold:false}};
    case 'glossaryDocument':return {kind:'word.insertContentControl',controlType:'building-block',value:'',title:'North',glossaryName:'North'};
    case 'recipients':return {kind:'word.setMailMergeRecipientIncluded',ordinal:1,include:false};
    default:return {kind:'word.replaceText',search:'North',replacement:'South',all:false};
  }
}

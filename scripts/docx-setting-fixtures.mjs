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
// Synthetic extensions apply only to the scratch copy of the gallery sample.
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';
import assert from 'node:assert/strict';
export const gallery='docx-83-native-cover-gallery.docx';
export const main='word/document.xml',settings='word/settings.xml',web='word/webSettings.xml';
export const library='word/glossary/document.xml',options='word/glossary/options.xml',online='word/glossary/browser.xml';
export const guid='{C744A11D-58B3-47AA-8A81-7D28339E62E5}';
const links='word/glossary/_rels/document.xml.rels',rootLinks='word/_rels/document.xml.rels';
const types='[Content_Types].xml';
const ns='http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const rel='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const packageNs='http://schemas.openxmlformats.org/package/2006/relationships';
const type='application/vnd.openxmlformats-officedocument.wordprocessingml.';
const element=(name,inner,space=ns)=>'<w:'+name+' xmlns:w="'+space+'" xmlns:r="'+rel+'" xmlns:x="urn:docx-test:local">'+inner+'</w:'+name+'>';
const link=(id,role,path,external=false)=>'<Relationship Id="'+id+'" Type="'+rel+'/'+role+'" Target="'+path+'"'+(external?' TargetMode="External"':'')+'/>';
const target=id=>'https://example.invalid/local/'+id+'.dotx';
export function settingParts(parts,variant='normal'){
  const patch=(file,find,value)=>{
    const text=strFromU8(parts[file]);assert.match(text,typeof find==='string'?new RegExp(find):find);
    parts[file]=strToU8(text.replace(find,value));
  };
  const add=(path,role,body)=>{
    parts[path]=strToU8(body);
    patch(types,'</Types>','<Override PartName="/'+path+'" ContentType="'+type+role+'+xml"/></Types>');
  };
  const relation=(role,path)=>patch(links,'</Relationships>',link('own'+role,role,path)+'</Relationships>');
  const template=(path,key)=>{
    const local=path.replace(/([^/]+)$/u,'_rels/$1.rels');
    parts[local]=strToU8('<Relationships xmlns="'+packageNs+'">'+link('rTemplate','attachedTemplate',target(key),true)+'</Relationships>');
  };
  // A custom vocabulary with overlapping local names must not become a
  // native zoom, proofing state, display rule, or editing restriction.
  const display='<x:view w:val="print"/><w:view w:val="outline"/><x:zoom w:percent="666"/>'+
    '<w:zoom w:val="fullPage" x:percent="3" w:percent="125"/><w:embedTrueTypeFonts w:val="false"/>'+
    '<w:embedSystemFonts/><w:saveSubsetFonts w:val="0"/><x:trackRevisions/>'+
    '<x:documentProtection w:edit="readOnly" w:enforcement="1"/><w:proofState w:grammar="clean" w:spelling="dirty"/>'+
    '<w:attachedTemplate r:id="rTemplate"/><w:revisionView w:comments="1" w:insDel="0"/>'+
    '<w:trackRevisions w:val="false"/><w:evenAndOddHeaders/><w:strictFirstAndLastChars/>'+
    '<w:noLineBreaksBefore w:lang="zh-CN" w:val="！）"/><w:noLineBreaksAfter w:lang="zh-CN" w:val="（"/>'+
    '<w:compat><w:noLeading/><x:usePrinterMetrics/><w:applyBreakingRules w:val="0"/>'+
    '<w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat>';
  const webContent='<x:encoding w:val="A"/><w:encoding w:val="UTF-8"/><w:optimizeForBrowser w:target="W3C HTML5"/>'+
    '<w:relyOnVML/><w:allowPNG w:val="0"/><x:allowPNG/><w:pixelsPerInch w:val="96"/>'+
    '<w:targetScreenSz w:val="1024x768"/><x:retained x:val="opaque"/>';
  parts[settings]=strToU8(element('settings','<w:writeProtection w:recommended="1"/>'+display));
  parts[web]=strToU8(element('webSettings',webContent));
  template(settings,'main');
  relation('settings','options.xml');relation('webSettings','browser.xml');
  add(options,'settings',element('settings','<w:view w:val="web"/><w:zoom w:percent="93%"/>'+
    '<w:attachedTemplate r:id="rTemplate"/><w:trackRevisions/><w:evenAndOddHeaders w:val="false"/>'));
  template(options,'library');
  add(online,'webSettings',element('webSettings','<w:encoding w:val="GB18030"/><w:allowPNG/>'));
  relation('comments','comments.xml');
  add('word/glossary/comments.xml','comments',element('comments',
    '<w:comment w:id="8" w:author="Reviewer"><w:p><w:r><w:t>Gallery only</w:t></w:r></w:p></w:comment>'));
  relation('styles','styles.xml');
  add('word/glossary/styles.xml','styles',element('styles',
    '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="Library heading"/><w:rPr><w:color w:val="563C2A"/></w:rPr></w:style>'));
  relation('numbering','numbering.xml');
  add('word/glossary/numbering.xml','numbering',element('numbering',
    '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="8"/><w:numFmt w:val="decimal"/>'+
    '<w:lvlText w:val="G%1."/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>'));
  patch(library,'<w:name w:val="Briefing paragraph"/>','<w:name w:val="Briefing paragraph" w:decorated="false"/><w:style w:val="Heading1"/>');
  patch(library,/<w:gallery w:val="autoTxt"\/><\/w:category>/u,'$&<w:types w:all="0"><w:type w:val="autoExp"/></w:types>');
  patch(library,'<w:p><w:r><w:t>Repeat the observations','<w:p><w:pPr><w:pStyle w:val="Heading1"/>'+
    '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>'+
    '<w:commentRangeStart w:id="8"/><w:r><w:t>Repeat the observations');
  patch(library,'next shift log.</w:t></w:r>','$&<w:commentRangeEnd w:id="8"/><w:r><w:commentReference w:id="8"/></w:r>');
  patch(library,'</w:behaviors></w:docPartPr><w:docPartBody><w:p><w:pPr><w:pStyle',
    '</w:behaviors><w:guid w:val="'+guid+'"/></w:docPartPr><w:docPartBody><w:p><w:pPr><w:pStyle');
  if(variant==='ambiguous'){
    add('word/glossary/additional.xml','document.glossary',element('glossaryDocument','<w:docParts/>'));
    patch(library,'</w:behaviors>','$&<w:guid w:val="'+guid.toLowerCase()+'"/>');
    patch(options,'<w:view w:val="web"/>','<w:view w:val="normal"/>');
    patch(links,'</Relationships>',link('extra','settings','options.xml')+'</Relationships>');
  }
  if(variant==='absent'){
    delete parts[settings];delete parts['word/_rels/settings.xml.rels'];
    patch(rootLinks,/<Relationship [^>]*Type="[^"]+\/settings"[^>]*\/>/u,'');
    patch(types,/<Override [^>]*PartName="\/word\/settings.xml"[^>]*\/>/u,'');
  }
  if(variant==='missing'){parts[settings]=strToU8(element('settings','<w:zoom w:val="bestFit"/>'))}
  if(variant==='wrong-root')parts[options]=strToU8(element('webSettings','<w:allowPNG/>'));
  if(variant==='strict'){
    const strict='http://purl.oclc.org/ooxml/wordprocessingml/main';
    parts[settings]=strToU8(element('settings',display.replace('w:percent="125"','w:percent="125%"'),strict));
    // The main story and its relationship attributes must use the
    // same vocabulary as the web settings they own.
    const strictRel='http://purl.oclc.org/ooxml/officeDocument/relationships';
    for(const path of Object.keys(parts)) {
      if(!/\.(?:rels|xml)$/u.test(path))continue;
      const xml=strFromU8(parts[path]);
      const revised=xml.replaceAll(ns,strict).replaceAll(rel,strictRel);
      if(xml!==revised)parts[path]=strToU8(revised);
    }
  }
}
export function settingSeed(variant){
  return input=>{
    const parts=unzipSync(input);settingParts(parts,variant);return zipSync(parts);
  };
}

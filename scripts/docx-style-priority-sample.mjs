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
import assert from 'node:assert/strict';
import {strFromU8,strToU8} from 'fflate';

export const styleParts=['word/styles.xml','word/stylesWithEffects.xml'];
export const linkedStyles=['TransferNote','ReadingEmphasis','StationTable','StationSequence'];

// Add the extension attributes and numbering links missing in the source
// fixture. All tested style edits run against the resulting document session.
export function stylePrioritySample(parts,method){
  const patch=(key,convert)=>{
    const previous=strFromU8(parts[key]),result=convert(previous);
    assert.notEqual(result,previous,key);
    parts[key]=strToU8(result);
  };
  patch('word/settings.xml',xml=>xml.replace('<w:defaultTabStop ', '<w:stylePaneSortMethod w:val="'+method+'"/><w:defaultTabStop '));
  for(const [index,key] of styleParts.entries())patch(key,xml=>xml
    .replace('<w:styles ', '<w:styles xmlns:custom="urn:mokrew:style-priority" ')
    .replace(/mc:Ignorable="([^"]+)"/u,'mc:Ignorable="$1 custom"')
    .replace('</w:latentStyles>','<w:lsdException w:name="TransferNote" w:uiPriority="46"/></w:latentStyles>')
    .replace('w:styleId="TransferNote"','w:styleId="TransferNote" custom:hint="kept-'+index+'"')
    .replace('<w:name w:val="StationSequence"/>','<w:name w:val="StationSequence"/><w:pPr><w:numPr><w:numId w:val="195"/></w:numPr></w:pPr>'));
  patch('word/numbering.xml',xml=>xml.replace('<w:num w:numId=',[
    '<w:abstractNum w:abstractNumId="194"><w:styleLink w:val="StationSequence"/>',
    '<w:lvl w:ilvl="0"><w:start w:val="4"/><w:numFmt w:val="decimal"/><w:lvlText w:val="Fixture %1"/></w:lvl></w:abstractNum>',
    '<w:abstractNum w:abstractNumId="195"><w:numStyleLink w:val="StationSequence"/></w:abstractNum>',
    '<w:num w:numId="195"><w:abstractNumId w:val="194"/></w:num>',
    '<w:num w:numId="196"><w:abstractNumId w:val="195"/></w:num>',
    '<w:num w:numId=',
  ].join('')));
}

export function checkStyleParts(parts,priorities){
  for(const [index,key]of styleParts.entries()){
    const xml=strFromU8(parts[key]);
    assert.match(xml,/mc:Ignorable="w14(?: wp14)? custom"/u);
    assert.match(xml,new RegExp('custom:hint="kept-'+index+'"','u'));
    assert.match(xml,/<w:lsdException w:name="TransferNote" w:uiPriority="46"/u);
    assert.ok(xml.includes('w:val="'+(index?'EffectsAlias':'ShiftTransfer')+'"'));
    for(const [i,id]of linkedStyles.entries()){
      const node=xml.match(new RegExp('<w:style\\b[^>]*w:styleId="'+id+'".*?</w:style>','su'))?.[0];
      assert.ok(node,id);
      const priority=node.indexOf('<w:uiPriority');
      assert.ok(priority>node.indexOf('<w:name') && priority>node.indexOf('<w:link') && priority>node.indexOf('<w:basedOn'));
      for(const tag of ['qFormat','pPr','rPr','tblPr'])if(node.includes('<w:'+tag))assert.ok(node.indexOf('<w:'+tag)>priority);
      assert.deepEqual([...node.matchAll(/<w:uiPriority\b[^>]* w:val="([^"]+)"/gu)].map(match=>Number(match[1])),[priorities[i]]);
    }
  }
}

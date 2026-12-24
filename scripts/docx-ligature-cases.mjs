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
import {unzipSync,strFromU8,strToU8,zipSync} from 'fflate';
import assert from 'node:assert/strict';
export const filename='docx-94-canal-shift-smartart-hierarchy.docx',main='word/document.xml';
export const styles=['none','standard','contextual','standardContextual','historical','standardHistorical',
  'contextualHistorical','standardContextualHistorical','discretional','standardDiscretional',
  'contextualDiscretional','standardContextualDiscretional','historicalDiscretional','standardHistoricalDiscretional',
  'contextualHistoricalDiscretional','all'];
export const token='office affinity fluent';
export const missing='Uninstalled Typographic Face 827';
export const id=n=>'word:para:'+(0x48A10000+n).toString(16).toUpperCase();
export function fixture(bytes,{enabled=true,family='Baskerville'}={}){
  const parts=unzipSync(bytes);
  const rows=[...styles,'standard','futureCombination'].map((choice,i)=>{
    const name=i===16?missing:family;
    return '<w:p w14:paraId="'+id(i).slice(-8)+'"><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr>'+
      '<w:r><w:rPr><w:rFonts w:ascii="'+name+'" w:hAnsi="'+name+'"/><w:sz w:val="34"/>'+
      '<w14:ligatures w14:val="'+choice+'"/></w:rPr><w:t>'+token+'</w:t></w:r></w:p>';
  });
  const xml=strFromU8(parts[main]);
  assert.ok(xml.includes('<w:body>'));
  parts[main]=strToU8(xml.replace('<w:body>','<w:body>'+rows.join('')));
  if (!enabled) {
    const path='word/settings.xml',settings=strFromU8(parts[path]);
    assert.ok(settings.includes('enableOpenTypeFeatures'));
    parts[path]=strToU8(settings.replace(/<w:compatSetting w:name="enableOpenTypeFeatures"[^>]*\/>/u,''));
  }
  return zipSync(parts);
}
export const values=p=>p.runs.filter(r=>r.text).map(r=>[r.text,r.openType?.ligatures,r.openTypeEnabled,r.asciiFont]);

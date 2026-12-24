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
import { installed } from './document-check.mjs';
// D148/D149 are opened unchanged first. Only the private test copy gets
// conflicting RGB + theme declarations and a one-cell table.
import assert from 'node:assert/strict';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';
import {sha,main} from './docx-edition-inputs.mjs';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');

export const artFiles=['strict','transitional'].map(f=>'docx-99-'+f+'-annex-f-art-borders.docx');
const digests=['11bf27de17646741d9e935f28c6818bea8a50819d2a68cbc480d46d7f9c0386a',
  '19cc3799b5fd842825e644bff31732f1b9187bdca3f36c360285ce6fbe7c2d80'];
const line=' w:val="single" w:sz="24" w:color="11EE00" w:themeColor="accent1" w:themeTint="80"';
const auto=' w:val="single" w:sz="24" w:color="auto"';
const fill='<w:shd w:val="clear" w:fill="00EEDD" w:themeFill="accent2" w:themeFillShade="40"/>';
const edges='<w:top'+line+'/><w:left w:val="nil"/><w:bottom'+auto+'/><w:right w:val="none"/>';
export function surfaceCopy(name,bytes){
  assert.equal(sha(bytes),digests[artFiles.indexOf(name)]);
  const doc=open(name,bytes);
  let parts;
  try{
    assert.deepEqual(doc.ast().word.sections.map(s=>s.pageLayout.pageBorders.edges.top.style),['apples','palmsColor','waveline']);
    doc.apply({kind:'word.setDocumentTheme',colors:{accent1:'000000',accent2:'FFFFFF'}});
    parts=unzipSync(doc.save());
  }finally{doc.close();}
  const p='<w:p><w:pPr><w:pBdr>'+edges+'</w:pBdr>'+fill+'</w:pPr><w:r><w:t>Review line</w:t></w:r></w:p>';
  const cellEdges=edges.replace('<w:left ','<w:start ').replace('<w:right ','<w:end ');
  const table='<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="5400"/></w:tblGrid>'+
    '<w:tr><w:tc><w:tcPr><w:tcBorders>'+cellEdges+'</w:tcBorders>'+fill+'</w:tcPr><w:p><w:r><w:t>Review cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>';
  const xml=strFromU8(parts[main]).replace('<w:body>','<w:body>'+p+table)
    .replace(/<w:pgBorders [^>]+>[\s\S]*?<\/w:pgBorders>/u,
      '<w:pgBorders w:offsetFrom="page">'+edges.replaceAll('<w:top ','<w:top w:space="14" ').replaceAll('<w:bottom ','<w:bottom w:space="14" ')+'</w:pgBorders>');
  assert.ok(xml.includes(table)&&xml.includes('w:space="14"'));
  parts[main]=strToU8(xml);
  return zipSync(parts,{mtime:new Date(2001,0,1)});
}
export function inspectSurfaces(word,stroke,fill){
  const [paragraph,table]=word.blocks,cell=table.rows[0].cells[0];
  const page=word.sections[0].pageLayout.pageBorders.edges;
  for(const [source,effective]of [[paragraph.directParagraphFormat,paragraph.paragraphFormat],[cell.directCellProperties,cell]]){
    assert.equal(source.borders.top.color,'#11EE00');
    assert.equal(source.borders.top.themeColor,'accent1');
    assert.equal(source.borders.top.themeTint,'80');
    assert.equal(source.shading.fill,'#00EEDD');
    assert.equal(source.shading.themeFill,'accent2');
    assert.equal(source.shading.themeFillShade,'40');
    assert.equal(effective.shading.fill,'#'+fill);
    assert.equal(effective.borders.top.color,'#'+stroke);
    assert.equal(effective.borders.bottom.color,undefined);
  }
  assert.equal(page.top.color,'11EE00');
  assert.equal(page.top.resolvedColor,stroke);
  assert.equal(page.bottom.color,'auto');
  for(const e of [paragraph.paragraphFormat.borders,cell.borders,page]){
    assert.equal(e.top.size,3);
    assert.equal(e.left.style,'nil');
    assert.equal(e.right.style,'none');
  }
  return {page,paragraph:paragraph.paragraphFormat,cell:{borders:cell.borders,shading:cell.shading}};
}

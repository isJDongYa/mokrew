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
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync} from 'fflate';

export function ownerImageParts(input){
  // Only the copy in memory gets a header. The body shares one image twice.
  const name='docx-23-valve-marker-pictures.docx';
  const parts=unzipSync(readFileSync(join(input,name)));
  const body=Buffer.from(parts['word/document.xml']).toString();
  const root=body.match(/<w:document\b[^>]+>/)[0].replace('<w:document','<w:hdr');
  const picture=body.match(/<w:drawing>[\s\S]*?<\/w:drawing>/)[0].replace('<wp:docPr id="1"', '<wp:docPr id="98"');
  assert.match(picture,/r:embed="rId9"/);
  const file=readFileSync(join(input,'docx-72-berth-route.png'));
  const header='word/header1.xml', resource='word/media/header.png';
  parts[resource]=file;
  parts[header]=Buffer.from(root+'<w:p><w:r>'+picture+'</w:r></w:p></w:hdr>');
  const relpath='word/_rels/document.xml.rels', type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/';
  const patch=(path,token,extra)=>{
    const xml=Buffer.from(parts[path]).toString();
    assert.ok(xml.includes(token));
    parts[path]=Buffer.from(xml.replace(token,extra+token));
  };
  parts['word/_rels/header1.xml.rels']=Buffer.from('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+
    '<Relationship Id="rId9" Type="'+type+'image" Target="media/header.png"/></Relationships>');
  patch(relpath,'</Relationships>','<Relationship Id="rHead" Type="'+type+'header" Target="header1.xml"/>');
  parts['word/document.xml']=Buffer.from(body.replace(/<w:sectPr\b[^>]*>/,'$&<w:headerReference w:type="default" r:id="rHead"/>'));
  patch('[Content_Types].xml','</Types>','<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>');
  return {name,parts,file,header,relpath,resource};
}

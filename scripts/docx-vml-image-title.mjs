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
// These fixtures have a producer's unqualified title on v:imagedata.
// CT_ImageData declares only o:title. Pin that one diagnostic, then prove
// that qualifying only this attribute in a separate copy clears the report.
import assert from 'node:assert/strict';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
import {main,sha} from './docx-edition-inputs.mjs';

export function assertVmlTitleDiagnostic(report,xpath){
  assert.equal(report.invalidParts,1);
  assert.equal(report.issueCount,1);
  assert.deepEqual(report.issues.map(i=>[i.part,i.category,i.xpath]),[[main,'structure',xpath]]);
  assert.match(report.issues[0].detail,/imagedata'.*attribute 'title'.*not allowed/iu);
}

export async function validateQualifiedVmlTitle(bytes){
  const {createDocxDocumentSession:open}=await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
  const entries=unzipSync(bytes);
  const adjusted=strFromU8(entries[main]).replace(/<v:imagedata title="/u,
    '<v:imagedata xmlns:officeTitle="urn:schemas-microsoft-com:office:office" officeTitle:title="');
  assert.notEqual(adjusted,strFromU8(entries[main]));
  entries[main]=strToU8(adjusted);
  const fixed=zipSync(entries,{mtime:new Date(2001,0,1)});
  const session=open('qualified.docx',fixed);
  try{
    const result=await session.validateSchema();
    assert.equal(result.invalidParts,0,JSON.stringify(result.issues));
    assert.equal(result.issueCount,0);
    return {package:sha(fixed),xml:sha(entries[main]),invalidParts:result.invalidParts};
  }finally{session.close()}
}

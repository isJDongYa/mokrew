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
// Part 1 §15.2.6 and Part 4 §13.2.6 use a different spelling from the annex XSDs.
import assert from 'node:assert/strict';
import { writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { zipSync, unzipSync } from 'fflate';
import { sha256 as sha } from '../pptx-external-agent-roundtrip.mjs';
import { decks, session as runtime } from './support/deck.mjs';
import { applyWithHistory, archiveModes, editions, validateParts, writeCopy } from './support/native-edits.mjs';

const { read: sample, output: out, build } = decks('custom-xml-spellings');
const { createPptxDocumentSession: open } = await runtime();
const part='customXml/relationship-properties.xml';
const zip=data=>Buffer.from(zipSync(data,{mtime:new Date('2001-01-01T00:00:00Z')}));
for (const family of ['strict','transitional']) test('CX-003/004 '+family+' preserve the prose namespace and validate all fields',async()=>{
  const file='pptx-relationships-'+family+'-metadata.pptx';
  const original=sample('regressions/relationship-witnesses/'+file);
  const data=unzipSync(original);
  const schema=family==='strict'?'http://purl.oclc.org/ooxml/officeDocument/customXml'
    :'http://schemas.openxmlformats.org/officeDocument/2006/customXml';
  const prose=schema+'DataProps';
  const authored=Buffer.from(data[part]).toString().replace('xmlns:ds="'+schema+'"','xmlns:ds="'+prose+'"');
  assert.ok(authored.includes('xmlns:ds="'+prose+'"'));
  data[part]=Buffer.from(authored);
  const copy=family==='strict'?original:zip(data);
  const report={build,file,source:sha(original),copy:sha(copy),schema,prose,checks:[],saved:[]};
  for(const [kind,xml] of [['valid',authored],['missing',authored.replace(/ ds:uri="[^"]*"/u,'')],
    ['bad-guid',authored.replace(/ds:itemID="[^"]*"/u,'ds:itemID="invalid"')],['wrong-root',authored.replaceAll('ds:datastoreItem','ds:wrong')]]) {
    const bytes=kind==='valid'?copy:zip({...data,[part]:Buffer.from(xml)});
    const doc=open(file,bytes);
    try {
      for(const edition of editions) {
        const result=await doc.validateSchema({part,edition});
        if (kind!=='wrong-root') {
          assert.deepEqual(result.customXmlNamespaceProjections,[part]);
          assert.equal(result.schemas[part],'shared-customXmlDataProperties.xsd');
          assert.equal(result.checkedParts,1);
        }
        assert.equal(result.invalidParts,Number(kind!=='valid'),kind);
        report.checks.push({kind,edition,issues:result.issues});
      }
    } finally { doc.close(); }
  }
  const d=open(file,copy);
  try {
    const item=doc=>doc.ast().presentation.package.customXml.find(row=>row.propertiesPart===part);
    const before=item(d);
    assert.equal(before.schemas[0],'urn:test1:relationship-witness');
    const command={kind:'presentation.setCustomXmlMetadata',partPath:before.partPath,role:'schemaReference',index:0,field:'uri',value:'urn:changed'};
    applyWithHistory(d,command);
    assert.equal(item(d).schemas[0],command.value);
    for(const archiveMode of archiveModes) {
      const name=family+'-'+archiveMode+'.pptx';
      const bytes=writeCopy(d,join(out,name),archiveMode,part);
      const saved=unzipSync(bytes);
      assert.deepEqual(Object.keys(saved).sort(),Object.keys(data).sort());
      for(const path of Object.keys(data)) if (path!==part) assert.deepEqual(saved[path],new Uint8Array(data[path]));
      assert.ok(Buffer.from(saved[part]).toString().includes('xmlns:ds="'+prose+'"'));
      const reopened=open(name,bytes);
      try {
        assert.deepEqual(item(reopened),item(d));
        const checks=await validateParts(reopened,part);
        report.saved.push({name,sha256:sha(bytes),checks});
      } finally { reopened.close(); }
    }
  } finally { d.close(); }
  writeFileSync(join(out,family+'-custom-xml.json'),JSON.stringify(report));
});

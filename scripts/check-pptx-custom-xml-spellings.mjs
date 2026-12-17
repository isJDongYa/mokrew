// Part 1 §15.2.6 and Part 4 §13.2.6 use a different spelling from the annex XSDs.
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { join,resolve } from 'node:path';
import { readFileSync,mkdirSync,writeFileSync } from 'node:fs';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';
import { zipSync,unzipSync } from 'fflate';

const [fixtures,out]=process.argv.slice(2).map(path=>resolve(path));
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const load=path=>import(pathToFileURL(join(tree,'node_modules/@mokrew',path)));
const {createPptxDocumentSession}=await load('growth.document.pptx/dist/engine/pptxRuntime/session.js');
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const part='customXml/relationship-properties.xml';
const editions=['ecma-2016','iso-2026'];
const zip=data=>Buffer.from(zipSync(data,{mtime:new Date('2001-01-01T00:00:00Z')}));
mkdirSync(out,{recursive:true});
for (const family of ['strict','transitional']) test('CX-003/004 '+family+' preserve the prose namespace and validate all fields',async()=>{
  const file='pptx-relationships-'+family+'-metadata.pptx';
  const original=readFileSync(join(fixtures,'regressions/relationship-witnesses',file));
  const data=unzipSync(original);
  const schema=family==='strict'?'http://purl.oclc.org/ooxml/officeDocument/customXml'
    :'http://schemas.openxmlformats.org/officeDocument/2006/customXml';
  const prose=schema+'DataProps';
  const authored=Buffer.from(data[part]).toString().replace('xmlns:ds="'+schema+'"','xmlns:ds="'+prose+'"');
  assert.ok(authored.includes('xmlns:ds="'+prose+'"'));
  data[part]=Buffer.from(authored);
  const copy=family==='strict'?original:zip(data);
  const report={file,source:sha(original),copy:sha(copy),schema,prose,checks:[],saved:[]};
  for(const [kind,xml] of [['valid',authored],['missing',authored.replace(/ ds:uri="[^"]*"/u,'')],
    ['bad-guid',authored.replace(/ds:itemID="[^"]*"/u,'ds:itemID="invalid"')],['wrong-root',authored.replaceAll('ds:datastoreItem','ds:wrong')]]) {
    const bytes=kind==='valid'?copy:zip({...data,[part]:Buffer.from(xml)});
    const doc=createPptxDocumentSession(file,bytes);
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
    doc.close();
  }
  const d=createPptxDocumentSession(file,copy);
  const item=doc=>doc.ast().presentation.package.customXml.find(row=>row.propertiesPart===part);
  const before=item(d);
  assert.equal(before.schemas[0],'urn:test1:relationship-witness');
  const command={kind:'presentation.setCustomXmlMetadata',partPath:before.partPath,role:'schemaReference',index:0,field:'uri',value:'urn:changed'};
  assert.ok(d.preflight(command).changed);
  assert.ok(d.apply(command).changed);
  assert.equal(item(d).schemas[0],command.value);
  assert.ok(d.undo());
  assert.deepEqual(item(d),before);
  assert.ok(d.redo());
  for(const archiveMode of ['full','incremental']) {
    const name=family+'-'+archiveMode+'.pptx';
    const written=d.serialize({archiveMode});
    writeFileSync(join(out,name),written);
    const bytes=readFileSync(join(out,name));
    const saved=unzipSync(bytes);
    assert.deepEqual(Object.keys(saved).sort(),Object.keys(data).sort());
    for(const path of Object.keys(data)) if (path!==part) assert.deepEqual(saved[path],new Uint8Array(data[path]));
    assert.ok(Buffer.from(saved[part]).toString().includes('xmlns:ds="'+prose+'"'));
    const reopened=createPptxDocumentSession(name,bytes);
    assert.deepEqual(item(reopened),item(d));
    for(const edition of editions) {
      const result=await reopened.validateSchema({part,edition});
      assert.equal(result.invalidParts,0);
      assert.equal(result.checkedParts,1);
    }
    report.saved.push({name,sha256:sha(bytes)});
    reopened.close();
  }
  d.close();
  writeFileSync(join(out,family+'-custom-xml.json'),JSON.stringify(report));
});

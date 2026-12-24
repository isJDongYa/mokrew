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
import { documentCheck, installed } from '../document-check.mjs';
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { join, posix } from 'node:path';
import { test } from 'node:test';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { channel } from 'node:diagnostics_channel';
import { aLetter, mailMergeFixtures } from '../docx-mail-merge-cases.mjs';

const checkFiles = documentCheck('docx', 'mail-merge');
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { compileDocxArchive } = await installed('growth.document.docx/dist/engine/docxRuntime/compiler/package.js');
const { flattenWordMailMergeRecord, materializeWordMailMergeRecord } = await installed('growth.document.docx/dist/engine/docxRuntime/wordMailMergeRuntime.js');
const { readOoxmlArchive } = await installed('document/dist/opc/opc/package.js');

const samples = checkFiles.root;
const output = checkFiles.output;
const root = join(samples, '__echoink_document_fixtures__', 'docx');
const [file, protectedSample, source] = mailMergeFixtures;
const input = readFileSync(join(root, file)), table = readFileSync(join(root, source));
const importSource = { kind: 'word.setMailMergeSource', sourceName: source, dataBase64: table.toString('base64') };
const onlyActive = [0, 2, 3];
const imported = () => {
  const session = open(file, input);
  session.apply(importSource);
  return session;
};
const configured = () => {
  const session = imported();
  const current = session.ast().word.mailMergeSource.mappings;
  session.apply({ kind: 'word.setMailMergeMappings', mappings: { ...current, 'First Name': 'Given', 'Last Name': 'Family' } });
  return session;
};
const results = snapshot => snapshot.word.blocks.filter(block => block.type === 'paragraph').map(block => block.text);
const decoded = file => Buffer.from(file.base64, 'base64');
const part = (ast, path) => ast.xmlParts.find(part => part.path === path);
const docPart = 'word/document.xml';
const settingsPart = 'word/settings.xml';
const settingsRelationships = 'word/_rels/settings.xml.rels';

function copy(name, bytes) {

  writeFileSync(join(output, name), bytes);
}

test('DOCX-E232 imports explicit UTF-8 CSV from an unresolved linked source and persists unmodified input in native settings', () => {
  const session = open(file, input);
  assert.deepEqual(session.ast().word.mailMergeSource, { kind: 'external', sourceName: 'Operational-Recipients.csv' });
  assert.throws(() => session.previewMailMerge({ index: 0 }), /Select an available/u);
  const protection = open(protectedSample, readFileSync(join(root, protectedSample)));
  assert.throws(() => protection.apply(importSource), /protected|只读保护/u);
  assert.throws(() => session.apply({ ...importSource, sourceName: 'unsupported.pdf' }), /requires a CSV/u);
  const initial = session.ast();
  const mutation = session.apply(importSource);
  const pending = session.ast();
  assert.equal(pending.mainPart, initial.mainPart);
  assert.deepEqual(mutation.changedParts, ['[Content_Types].xml', settingsRelationships, pending.word.mailMergeSource.partPath, settingsPart]);
  for (const path of ['[Content_Types].xml', settingsRelationships, settingsPart]) assert.equal(part(pending, path).modified, true);
  assert.equal(pending.container.relationshipSets.find(item => item.sourcePart === settingsPart).relationships.some(item =>
    item.resolvedTarget === pending.word.mailMergeSource.partPath && item.type.endsWith('/mailMergeSource')), true);
  const saved = session.save();
  const reopened = open(file, saved);
  const data = reopened.ast().word.mailMergeSource;
  assert.equal(data.kind, 'table');
  assert.equal(data.records.length, 4);
  assert.equal(data.columns[12], 'Dispatch note');
  assert.equal(data.records[0][12], 'Deliver Monday, before noon.\nUse gate three.');
  assert.deepEqual(reopened.readPart(data.partPath), table);
  assert.match(reopened.readPart('word/settings.xml').toString(), /<w:dataType w:val="textFile"\/>/u);
  const relationships = reopened.readPart('word/_rels/settings.xml.rels').toString();
  assert.match(relationships, /Target="mailMerge\/docx-65-recipients\.csv" TargetMode="Internal"/u);
  assert.doesNotMatch(relationships, /Operational-Recipients/u);
  const resources = readOoxmlArchive(input);
  resources.set(data.partPath, table);
  session.close();
  assert.deepEqual(unzipSync(compileDocxArchive(pending, resources)), unzipSync(saved));
  copy('mail-merge-template-native.docx', saved);
});

test('DOCX-P224/E235 stores and reopens source column names and semantic mappings in native ODSO field structures', () => {
  const session = configured();
  const reopened = open(file, session.save());
  assert.equal(reopened.ast().word.mailMergeSource.mappings['First Name'], 'Given');
  assert.equal(reopened.ast().word.mailMergeSource.mappings['Last Name'], 'Family');
  assert.ok(reopened.ast().word.settings.mailMerge.odso.fieldMappings.some(item => item.mappedName === 'First Name' && item.name === 'Given' && item.column === 1));
  assert.match(reopened.readPart('word/settings.xml').toString(),
    /<w:name w:val="Given"\/><w:mappedName w:val="First Name"\/><w:column w:val="1"\/>/u);
});

test('DOCX-E236 inserts the Word Next Record field at the requested caret and keeps its native representation', () => {
  const session = configured();
  const paragraph = session.ast().word.blocks.find(block => block.text === 'Additional rule: ');
  session.apply({ kind: 'word.insertField', paragraphId: paragraph.id, offset: paragraph.text.length, representation: 'simple',
    instruction: 'NEXT', result: '' });
  const reopened = open(file, session.save());
  assert.equal(reopened.ast().word.fields.find(field => field.paragraphId === paragraph.id).instruction, 'NEXT');
});

test('DOCX-E233/E234/E237/E238 and V021/V044/V055–V059/V078 use real recipient source rows without modifying template caches', () => {
  const session = configured();
  const template = session.save();
  const reopened = open(file, template);
  const preview = reopened.previewMailMerge({ rows: onlyActive, index: 0 });
  for (const [label, value] of Object.entries(aLetter)) assert.ok(results(preview).includes(label + ': ' + value), label);
  assert.equal(preview.mailMergePreview.record, 0);
  assert.equal(preview.mailMergePreview.count, 3);
  const incoming = reopened.previewMailMerge({ rows: onlyActive, index: 1 });
  assert.ok(results(incoming).includes('Recipient: Cleo Ford'));
  assert.ok(results(incoming).includes('Source ordinal: 3'));
  assert.ok(results(incoming).includes('Merge ordinal: 2'));
  const skipped = reopened.previewMailMerge({ index: 1 });
  assert.equal(skipped.mailMergePreview.record, 1);
  assert.equal(skipped.mailMergePreview.skipped, true);
  assert.deepEqual(reopened.serialize(), template);
  assert.ok(results(reopened.preview()).includes('Recipient: Previous recipient'));
});

test('DOCX-E239 generates a single native DOCX for multiple recipients with native page sections and no source link or database', () => {
  const session = configured();
  const template = session.save();
  const outputDoc = session.exportMailMerge({ destination: 'combined' });
  assert.equal(outputDoc.count, 3);
  const bytes = decoded(outputDoc);
  const merged = open(outputDoc.name, bytes);
  const content = results(merged.preview());
  assert.ok(content.includes('Recipient: Asha Lane') && content.includes('Recipient: Cleo Ford') && content.includes('Recipient: Denu Ali'));
  assert.ok(!content.includes('Recipient: Bo Chen'));
  assert.equal(merged.ast().word.sections.length, 3);
  assert.equal(merged.ast().word.mailMergeSource, undefined);
  assert.ok(!Object.keys(unzipSync(bytes)).some(path => path.includes('/mailMerge/')));
  assert.doesNotMatch(merged.readPart('word/document.xml').toString(), /MERGEFIELD|MERGEREC|MERGESEQ|NEXTIF|SKIPIF/u);
  assert.deepEqual(session.serialize(), template);
  copy('mail-merge-combined-native.docx', bytes);
});

test('DOCX derived recipient snapshot changes native fields and settings before compiler, sharing unchanged template resources', () => {
  const session = configured();
  const snapshot = session.ast();
  const original = readOoxmlArchive(input);
  const sourcePart = snapshot.word.mailMergeSource.partPath;
  original.set(sourcePart, table);
  const record = materializeWordMailMergeRecord(snapshot, original, file, { rows: [0, 3], index: 0, sequence: 1 });
  assert.equal(record.ast.mainPart.modified, true);
  assert.notEqual(record.ast.mainPart, snapshot.mainPart);
  assert.equal(part(record.ast, settingsPart), part(snapshot, settingsPart));
  assert.deepEqual(record.entries.get(docPart), original.get(docPart));
  assert.ok(results(record.ast).includes('Recipient: Asha Lane'));
  assert.ok(results(snapshot).includes('Recipient: Previous recipient'));
  const flattened = flattenWordMailMergeRecord(record, file);
  assert.equal(flattened.ast.word.mailMergeSource, undefined);
  assert.equal(flattened.entries.has(sourcePart), false);
  assert.equal(part(flattened.ast, settingsPart).modified, true);
  assert.deepEqual(flattened.entries.get(docPart), original.get(docPart));
  const archive = unzipSync(decoded(session.exportMailMerge({ destination: 'separate', rows: [0, 3] })));
  const recipientBytes = Object.values(archive)[0];
  session.close();
  const compiled = compileDocxArchive(flattened.ast, original);
  assert.deepEqual(unzipSync(compiled), unzipSync(recipientBytes));
  const reopened = open(file, compiled);
  assert.ok(results(reopened.ast()).includes('Recipient: Asha Lane'));
  assert.equal(reopened.ast().word.mailMergeSource, undefined);
  copy('mail-merge-detached-recipient-native.docx', compiled);
});

test('DOCX Strict configuration creates settings and recipient parts as one native transaction', async () => {
  const strict = 'docx-37-canal-service-notice-strict.docx';
  const bytes = readFileSync(join(root, strict));
  const session = open(strict, bytes);
  const initial = session.ast();
  assert.throws(() => session.apply({ kind: 'document.batch', commands: [importSource,
    { kind: 'word.setMailMergeRecipientIncluded', ordinal: 4, include: false }] }), /Select a recipient/u);
  assert.equal(session.ast(), initial);
  assert.deepEqual(session.serialize(), bytes);
  session.apply({ kind: 'document.batch', commands: [importSource,
    { kind: 'word.setMailMergeRecipientIncluded', ordinal: 1, include: false }] });
  const pending = session.ast();
  assert.equal(pending.mainPart, initial.mainPart);
  assert.deepEqual(pending.word.mailMergeSource.excludedRecords, [1]);
  assert.equal(pending.xmlParts.find(part => part.path.endsWith('/recipientData.xml') || part.path === 'recipientData.xml').modified, true);
  const save = session.save();
  const reopened = open(strict, save);
  assert.equal(reopened.ast().word.documentFamily, 'strict');
  assert.deepEqual(reopened.ast().word.mailMergeSource.excludedRecords, [1]);
  assert.equal((await reopened.validateSchema()).issueCount, 0);
  copy('docx-37-strict-mail-merge-native.docx', save);
});

test('DOCX-E240 emits each selected recipient in a separate openable native DOCX file', () => {
  const session = configured();
  const archive = unzipSync(decoded(session.exportMailMerge({ destination: 'separate', rows: [0, 3] })));
  const names = Object.keys(archive);
  assert.equal(names.length, 2);
  assert.ok(results(open(names[0], archive[names[0]]).preview()).includes('Recipient: Asha Lane'));
  assert.ok(results(open(names[1], archive[names[1]]).preview()).includes('Recipient: Denu Ali'));
});

test('DOCX-E241 projects the same filtered recipients for actual paginated print preview', () => {
  const session = configured();
  const print = session.exportMailMerge({ destination: 'print', rows: [0, 3] });
  assert.equal(print.recordCount, 2);
  assert.equal(print.word.sections.length, 2);
  const content = results(print);
  assert.ok(content.includes('Recipient: Asha Lane') && content.includes('Recipient: Denu Ali'));
  assert.ok(!content.includes('Recipient: Cleo Ford'));
});

test('DOCX-E242 exposes local email confirmation data from the mapped recipient column', () => {
  const session = configured();
  const { messages } = session.exportMailMerge({ destination: 'email', rows: [0, 3], subject: 'Dispatch verification' });
  assert.deepEqual(messages.map(({ to, subject, valid }) => [to, subject, valid]),
    [['asha@example.org', 'Dispatch verification', true], ['denu@example.org', 'Dispatch verification', true]]);
  assert.match(messages[0].body, /Recipient: Asha Lane/u);
});

test('DOCX-E243 writes a native Number 10 envelope page with real mapped address and optional return lines', () => {
  const session = configured();
  const result = session.exportMailMerge({ destination: 'envelope', rows: onlyActive, index: 1, sender: 'Rail Supply Dispatch\nNorth Office' });
  const envelope = open(result.name, decoded(result));
  const content = results(envelope.preview());
  assert.deepEqual(content, ['Rail Supply Dispatch\nNorth Office', 'Cleo Ford\nAccess Office\n73 Signal Road\nBath BA3 3AA\nUnited Kingdom']);
  assert.equal(envelope.ast().word.pageLayout.width, 684);
  assert.equal(envelope.ast().word.pageLayout.height, 297);
});

test('WM-28 local template preserves its header relationship, query metadata and mappings while independent letters drop them', async () => {
  const base = configured();
  base.apply({kind:'word.setMailMergeRecipientIncluded',ordinal:1,include:false});
  const template = unzipSync(base.save());
  const header = 'word/mailMerge/columns.csv';
  const connect = 'Data Source=OfflineRoster;Mode=Read';
  const query = "SELECT * FROM [OfflineRoster] WHERE [Status] = 'Active'";
  const replace = (name, before, after) => {
    const xml = strFromU8(template[name]);
    assert.ok(xml.includes(before),before);
    template[name] = strToU8(xml.replace(before,after));
  };
  template[header] = Buffer.from(table.toString('utf8').split('\n')[0]+'\n');
  replace('[Content_Types].xml','</Types>','<Override PartName="/'+header+'" ContentType="text/csv"/></Types>');
  replace(settingsRelationships,'</Relationships>',
    '<Relationship Id="rHeader" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/mailMergeHeaderSource" '+
    'Target="mailMerge/columns.csv" TargetMode="Internal"/></Relationships>');
  replace(settingsPart,'<w:dataType ','<w:linkToQuery/><w:dataType ');
  replace(settingsPart,'<w:dataSource ','<w:connectString w:val="'+connect+'"/><w:query w:val="'+query+'"/><w:dataSource ');
  replace(settingsPart,'<w:odso>','<w:headerSource r:id="rHeader"/><w:odso>');
  replace(settingsPart,'<w:src ','<w:table w:val="OfflineRoster"/><w:src ');
  const bytes = Buffer.from(zipSync(template));
  const dataPart = base.ast().word.mailMergeSource.partPath;
  const rulesPart = 'word/recipientData.xml';
  const summary = {file, header, dataPart, rulesPart, connect, query, openedSockets:0, letters:[]};
  const verify = (doc,excluded) => {
    const {word,container} = doc.ast();
    const mail = word.settings.mailMerge;
    assert.equal(mail.linkToQuery,true);
    assert.equal(mail.query,query);
    assert.equal(mail.connectionString,connect);
    assert.equal(mail.headerSourcePartPath,header);
    assert.equal(mail.dataSourcePartPath,dataPart);
    assert.equal(mail.odso.sourcePartPath,dataPart);
    assert.equal(mail.odso.table,'OfflineRoster');
    assert.equal(mail.odso.recipientDataPartPath,rulesPart);
    assert.deepEqual(doc.readPart(header),Buffer.from(template[header]));
    assert.deepEqual(doc.readPart(dataPart),table);
    const src = word.mailMergeSource;
    assert.equal(src.records.length,4);
    assert.equal(src.mappings['First Name'],'Given');
    assert.equal(src.mappings['Last Name'],'Family');
    assert.deepEqual(src.excludedRecords,excluded);
    const links=container.relationshipSets.find(set=>set.sourcePart===settingsPart).relationships
      .filter(link=>[header,dataPart,rulesPart].includes(link.resolvedTarget))
      .map(link=>({id:link.id,type:link.type.split('/').at(-1),part:link.resolvedTarget,mode:link.targetMode}))
      .sort((left,right)=>left.part.localeCompare(right.part));
    assert.deepEqual(links.map(link=>link.part).sort(),[header,dataPart,rulesPart].sort());
    if(summary.links)assert.deepEqual(links,summary.links);
    summary.links=links;
    const projection=doc.preview();
    assert.ok(results(projection).includes('Recipient: Previous recipient'));
    for(const path of [header,dataPart,rulesPart])assert.ok(!Object.hasOwn(projection.resources,path));
    const body = JSON.stringify(doc.read({scope:'body'}));
    assert.doesNotMatch(body,/OfflineRoster|SELECT \*|Asha Lane|Cleo Ford|columns\.csv/);
    assert.ok(body.includes('Previous recipient'));
  };
  const sockets = channel('net.client.socket');
  const count = () => {summary.openedSockets++};
  let doc;
  sockets.subscribe(count);
  try {
    doc = open(file,bytes);
    verify(doc,[1]);
  } finally { sockets.unsubscribe(count) }
  assert.equal(summary.openedSockets,0);
  const schema = async session => (await session.validateSchema()).issues.map(({part,detail,xpath})=>({part,detail,xpath}));
  assert.deepEqual(await schema(doc),await schema(base));
  base.close();
  doc.apply({kind:'word.setMailMergeRecipientIncluded',ordinal:2,include:false});
  verify(doc,[1,2]);
  assert.ok(doc.undo());
  verify(doc,[1]);
  assert.ok(doc.redo());
  verify(doc,[1,2]);
  const saved = doc.save();
  const archive = unzipSync(saved);
  assert.deepEqual(archive[docPart],template[docPart]);
  // The renewed recipient relationship can move in the relation set. The
  // projection above verifies each relationship's actual ID, role and target.
  assert.notDeepEqual(archive[rulesPart],template[rulesPart]);
  const cold = open(file,saved);
  verify(cold,[1,2]);
  summary.records = cold.ast().word.mailMergeSource.records.length;
  summary.excludedOrdinals = cold.ast().word.mailMergeSource.excludedRecords;
  summary.mappings = cold.ast().word.mailMergeSource.mappings;
  const select = [0,1,2,3];
  const display = cold.previewMailMerge({rows:select,index:1});
  assert.deepEqual([display.mailMergePreview.count,display.mailMergePreview.record],[2,3]);
  assert.ok(results(display).includes('Recipient: Denu Ali'));
  const letters = unzipSync(decoded(cold.exportMailMerge({rows:select,destination:'separate'})));
  assert.equal(Object.keys(letters).length,2);
  for (const [name,letter] of Object.entries(letters)) {
    const raw = unzipSync(letter);
    assert.doesNotMatch(Object.keys(raw).join('\n'),/mailMerge|recipientData|\.csv/i);
    assert.doesNotMatch(Object.values(raw).map(part=>Buffer.from(part).toString('utf8')).join('\n'),
      /mailMerge|OfflineRoster|recipientData|columns\.csv|Bo Chen|Cleo Ford|Previous recipient|MERGEFIELD/iu);
    const opened = open(name,Buffer.from(letter));
    assert.equal(opened.ast().word.mailMergeSource,undefined);
    const contact = results(opened.preview()).find(line=>line.startsWith('Recipient: '));
    summary.letters.push({name,contact});
    opened.close();
  }
  assert.deepEqual(summary.letters.map(row=>row.contact).sort(),['Recipient: Asha Lane','Recipient: Denu Ali']);
  assert.deepEqual(cold.serialize(),saved);
  cold.apply({kind:'word.setMailMergeSource',clear:true});
  const clean = unzipSync(cold.save());
  assert.doesNotMatch(Object.values(clean).map(part=>Buffer.from(part).toString('utf8')).join('\n'),/OfflineRoster|columns\.csv|recipientData|mailMergeSource/iu);
  assert.deepEqual(clean[docPart],archive[docPart]);
  cold.close();
  doc.close();
  copy('WM-28-template.docx',saved);
  copy('WM-28.json',JSON.stringify(summary,null,2)+'\n');
});

test('PT-17 separate embedded CSV and TSV sources from external links in both document families',async()=>{
  const strictName='docx-37-canal-service-notice-strict.docx';
  for(const [doc,ns] of [[file,'http://schemas.openxmlformats.org/officeDocument/2006/relationships'],
    [strictName,'http://purl.oclc.org/ooxml/officeDocument/relationships']]){
    for(const [ext,separator,media] of [['csv',',','text/csv'],['tsv','\t','text/tab-separated-values']]){
      const bytes=readFileSync(join(root,doc)),session=open(doc,bytes),original=session.ast();
      const rows=[['001','Lin','北海'],['002','Bo','']];
      const data=Buffer.from([['ID','Given','City'],...rows].map(row=>row.join(separator)).join('\r\n'));
      const sourceName='dispatch.'+ext;
      session.apply({kind:'word.setMailMergeSource',sourceName,dataBase64:data.toString('base64')});
      const check=s=>{
        const word=s.ast().word,source=word.mailMergeSource,odso=word.settings.mailMerge.odso;
        assert.equal(source.kind,'table');assert.deepEqual(source.records,rows);
        assert.equal(odso.columnDelimiter,separator.charCodeAt(0));
        assert.equal(odso.sourcePartPath,source.partPath);
        assert.equal(odso.fieldMappings.find(r=>r.mappedName==='City').column,2);
        assert.equal(source.mappings.City,'City');
        assert.equal(s.read({scope:'fields'}).word.mailMergeSource.recordCount,2);
        assert.equal(s.read({scope:'fields'}).word.mailMergeSource.records,undefined);
      };
      check(session);
      const draft=session.ast();
      assert.ok(session.undo());assert.equal(session.ast(),original);assert.deepEqual(session.serialize(),bytes);
      assert.ok(session.redo());assert.equal(session.ast(),draft);
      const saved=session.save(),parts=unzipSync(saved);
      const part=draft.word.mailMergeSource.partPath;
      assert.deepEqual(Buffer.from(parts[part]),data);
      const settings=draft.word.settings.partPath,owner=posix.dirname(settings);
      const relationships=posix.join(owner,'_rels',posix.basename(settings)+'.rels');
      const links=Buffer.from(parts[relationships]).toString();
      assert.ok(links.includes(ns+'/mailMergeSource"'));
      assert.ok(links.includes('Target="'+posix.relative(owner,part)+'"'));
      assert.doesNotMatch(links,/mailMergeSource[^>]*TargetMode="External"/u);
      assert.ok(Buffer.from(parts['[Content_Types].xml']).toString().includes('ContentType="'+media+'"'));
      const reopened=open(doc,saved);
      check(reopened);
      assert.equal((await reopened.validateSchema()).issueCount,0);
      copy('pt17-'+draft.word.documentFamily+'-'+ext+'.docx',saved);
      reopened.close();session.close();
    }
  }
});

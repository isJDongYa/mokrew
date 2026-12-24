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
import {mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {resolve,join} from 'node:path';
import {pathToFileURL} from 'node:url';
import {test} from 'node:test';
import {strFromU8,unzipSync} from 'fflate';
import CFB from 'cfb';

export const linkAttachmentFixture='xlsx-111-links-and-file-attachment.xlsx';
export const attachmentName='xlsx-111-校准记录.txt';
export const internalLink="'Operator''s record'!$D$4";
export const externalLink='https://example.invalid/survey?record=111&status=verified#release';
export const internalTip='Go to the operator result';
export const externalTip='Documentation only';
const part='xl/embeddings/oleObject1.bin';
const pngPart='xl/media/image1.png';
const drawingPart='xl/drawings/drawing1.xml';
const sheetPart='xl/worksheets/sheet1.xml';
const preview='iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=';

export function testLinkAttachmentPackage(original,saved,content,expectedInternalTip=internalTip) {
  const before=unzipSync(original), after=unzipSync(saved);
  for (const name of ['xl/workbook.xml','xl/sharedStrings.xml','xl/styles.xml','xl/worksheets/sheet2.xml']) assert.deepEqual(after[name],before[name],name);
  const sheet=strFromU8(after[sheetPart]);
  const internal=sheet.match(/<(?:\w+:)?hyperlink\b(?=[^>]*ref="A2")(?=[^>]*location="'Operator''s record'!\$D\$4")[^>]*\/>/u)?.[0];
  assert.ok(internal?.includes('tooltip="'+expectedInternalTip+'"'));
  assert.match(sheet,/<(?:\w+:)?hyperlink\b(?=[^>]*ref="A3")(?=[^>]*[a-z]+:id="rIdHyperlink1")(?=[^>]*tooltip="Documentation only")[^>]*\/>/u);
  assert.match(sheet,/<(?:\w+:)?oleObject\b(?=[^>]*progId="Package")(?=[^>]*dvAspect="DVASPECT_ICON")(?=[^>]*autoLoad="0")(?=[^>]*shapeId="1")(?=[^>]*r:id="rIdAttachment1")/u);
  assert.match(sheet,/<(?:\w+:)?objectPr\b[^>]*altText="xlsx-111-校准记录.txt"/u);
  assert.doesNotMatch(sheet,/<(?:\w+:)?objectPr\b[^>]*\br:id=/u);
  const relations=strFromU8(after['xl/worksheets/_rels/sheet1.xml.rels']);
  assert.match(relations,/Target="https:\/\/example\.invalid\/survey\?record=111&amp;status=verified#release"[^>]*TargetMode="External"/u);
  assert.match(relations,/Id="rIdAttachment1"[^>]*Type="[^"]+\/oleObject"[^>]*Target="\.\.\/embeddings\/oleObject1\.bin"/u);
  assert.doesNotMatch(relations,/Id="rIdImage"/u);
  assert.match(strFromU8(after['xl/drawings/_rels/drawing1.xml.rels']),/Id="rIdImage"[^>]*Type="[^"]+\/image"[^>]*Target="\.\.\/media\/image1\.png"/u);
  const xml=strFromU8(after[drawingPart]);
  assert.match(xml,/<xdr:twoCellAnchor>[\s\S]*?<xdr:col>1<\/xdr:col>[\s\S]*?<xdr:row>6<\/xdr:row>[\s\S]*?<xdr:cNvPr id="1" name="xlsx-111-校准记录.txt"/u);
  const ole=Buffer.from(after[part]);
  assert.equal(ole.subarray(0,8).toString('hex'),'d0cf11e0a1b11ae1');
  const streams=CFB.read(ole,{type:'buffer'});
  const native=Buffer.from(CFB.find(streams,'\x01Ole10Native').content);
  assert.ok(native.includes(content) && native.includes(Buffer.from(attachmentName,'utf16le')));
  const raster=Buffer.from(after[pngPart]);
  assert.equal(raster.subarray(0,8).toString('hex'),'89504e470d0a1a0a');
  return raster;
}

if (process.argv[1] && import.meta.url===pathToFileURL(resolve(process.argv[1])).href) {
  const fixtures=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/xlsx');
  const output=resolve(process.argv[3]??'dist/test-results/xlsx-worksheet-attachments');
  const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
  const {createXlsxDocumentSession:open}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')));
  const file=join(fixtures,linkAttachmentFixture), payload=readFileSync(join(fixtures,attachmentName));
  const original=readFileSync(file), doc=open(file,original);
  const workbook=state=>state.readWorkbookView({view:'workbench'}).workbook.sheets;
  const [board,target]=workbook(doc), sheetId=board.id;
  assert.throws(()=>doc.apply({kind:'sheet.setHyperlink',sheetId,range:'A2',target:'javascript:alert(1)'}),/blocked or unsafe/u);
  assert.deepEqual(doc.save(),original);
  const internal=doc.apply({kind:'sheet.setHyperlink',sheetId,range:'A2',location:internalLink,tooltip:internalTip});
  assert.equal(internal.structuralChanges[0].property,'hyperlink');
  doc.apply({kind:'sheet.setHyperlink',sheetId,range:'A3',target:externalLink,tooltip:externalTip});
  const attach={kind:'sheet.addFileAttachment',sheetId,cell:'B7',fileName:attachmentName,dataBase64:payload.toString('base64'),previewBase64:preview};
  assert.throws(()=>doc.apply({...attach,fileName:'../archive.txt'}),/attachment filename/u);
  assert.throws(()=>doc.apply({...attach,dataBase64:'invalid bytes'}),/Attachment bytes/u);
  const inserted=doc.apply(attach);
  assert.equal(inserted.structuralChanges[0].property,'drawings');
  const bytes=doc.save();
  testLinkAttachmentPackage(original,bytes,payload);
  const saved=open(file,bytes), [linked,destination]=workbook(saved);
  const cells=()=>saved.readWorkbookView({view:'grid',sheet:linked.id,rowStart:2,rowCount:2,columnStart:1,columnCount:1}).rows.flatMap(row=>row.cells);
  const drawing=linked.drawings[0];

  test('XLSX-E240 preserves distinct local workbook and trusted external hyperlink references after reopen',()=>{
    assert.equal(destination.id,target.id);
    const [local,web]=cells().map(cell=>cell.hyperlink);
    assert.equal(local.location,internalLink);
    assert.equal(local.tooltip,internalTip);
    assert.equal(local.kind,'internal');
    assert.equal(web.target,externalLink);
    assert.equal(web.tooltip,externalTip);
    assert.equal(web.kind,'external');
  });
  test('XLSX-E241 retains the selected local payload with its Unicode name, anchored icon and preview after native reopen',()=>{
    assert.equal(drawing.kind,'attachment');
    assert.equal(drawing.attachment.name,attachmentName);
    assert.deepEqual(drawing.anchor.from,{row:7,column:2,rowOffset:0,columnOffset:0});
    assert.deepEqual(drawing.anchor.to,{row:8,column:5,rowOffset:0,columnOffset:0});
    const asset=saved.readWorkbookView({view:'worksheet-attachment',sheet:linked.id,drawingId:drawing.id});
    assert.equal(asset.name,attachmentName);
    assert.deepEqual(Buffer.from(asset.base64,'base64'),payload);
    assert.deepEqual(saved.readPreviewResource(drawing.resourceId).bytes,Buffer.from(preview,'base64'));
  });
  mkdirSync(output,{recursive:true});
  writeFileSync(join(output,linkAttachmentFixture),bytes);
}

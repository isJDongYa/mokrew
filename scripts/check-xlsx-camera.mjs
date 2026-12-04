import assert from 'node:assert/strict';
import {mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {resolve,join} from 'node:path';
import {pathToFileURL} from 'node:url';
import {test} from 'node:test';
import {strFromU8,unzipSync} from 'fflate';

export const cameraFixture='xlsx-116-linked-camera-snapshot.xlsx';
export const cameraLabel='Intake survey camera';
export const cameraRequest="'Intake readings'!B2:D5";
export const cameraReference="'Intake readings'!$B$2:$D$5";
const cameraPart='xl/drawings/drawing2.xml';
const sourcePart='xl/drawings/drawing1.xml';
const bitmap='xl/media/image1.png';
const initialPng='iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=';

export function assertCameraPackage(original,native) {
  const source=unzipSync(original), deck=unzipSync(native);
  assert.deepEqual(deck[sourcePart],source[sourcePart],'source drawing survives byte-for-byte');
  const xml=strFromU8(deck[cameraPart]);
  assert.match(xml,/<xdr:oneCellAnchor>[\s\S]*?<xdr:col>1<\/xdr:col>[\s\S]*?<xdr:row>2<\/xdr:row>[\s\S]*?<xdr:pic>/u);
  assert.match(xml,/<a:ext uri="\{84589F7E-364E-4c9e-8A38-B11213B215E9\}"><a14:cameraTool cellRange="'Intake readings'!\$B\$2:\$D\$5" spid="0"/u);
  assert.match(xml,/<a:blip r:embed="rIdImage"/u);
  assert.match(strFromU8(deck['xl/drawings/_rels/drawing2.xml.rels']),/\/image"[^>]+Target="\.\.\/media\/image1\.png"/u);
  assert.match(strFromU8(deck['[Content_Types].xml']),/PartName="\/xl\/media\/image1\.png" ContentType="image\/png"/u);
  assert.equal(Buffer.from(deck[bitmap].slice(0,8)).toString('hex'),'89504e470d0a1a0a');
  return Buffer.from(deck[bitmap]);
}

if (process.argv[1] && import.meta.url===pathToFileURL(resolve(process.argv[1])).href) {
  const fixture=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/xlsx',cameraFixture);
  const output=resolve(process.argv[3]??'dist/test-results/xlsx-camera');
  const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
  const {createXlsxDocumentSession:open}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')));
  const original=readFileSync(fixture),session=open(fixture,original);
  const book=doc=>doc.readWorkbookView({view:'workbench'}).workbook.sheets;
  const [destination,source]=book(session);
  const details=(doc,request=cameraRequest)=>doc.readWorkbookView({view:'camera',sheet:destination.id,source:request});
  const initial=details(session);
  const at=(snapshot,ref)=>snapshot.cells.flatMap(row=>row.cells).find(cell=>cell.ref===ref);
  assert.equal(at(initial,'C4').value,'14.0');
  assert.equal(at(initial,'B2').style.backgroundColor,'#BED9E6');
  assert.equal(initial.cameraDrawings[0].drawing.name,'Inspection seal');
  assert.throws(()=>details(session,"'[Other.xlsx]Source'!A2:C3"),/in this workbook/u);
  assert.throws(()=>details(session,'A1:XFD1048576'),/4,096 cells/u);
  const camera=session.apply({kind:'sheet.addCamera',sheetId:destination.id,name:cameraLabel,source:cameraRequest,dataBase64:initialPng,
    anchor:{kind:'oneCell',from:{row:3,column:2},width:initial.width,height:initial.height}});
  assert.equal(camera.structuralChanges[0].property,'drawings');
  session.apply({kind:'sheet.setTypedCell',sheetId:source.id,cell:'C3',content:{kind:'number',value:11}});
  assert.equal(session.state().legacyFallbackCount,0);
  const saved=session.save();
  assert.deepEqual(assertCameraPackage(original,saved),Buffer.from(initialPng,'base64'));
  const reopened=open(fixture,saved);
  const [target]=book(reopened), item=target.drawings[0];

  test('XLSX-E231 adds a real scoped DrawingML Camera object and an OPC image fallback',()=>{
    assert.equal(item.kind,'camera');
    assert.equal(item.name,cameraLabel);
    assert.equal(item.camera.source,cameraReference);
    assert.equal(item.camera.legacyShapeId,'0');
    assert.deepEqual(item.anchor.from,{row:3,column:2,rowOffset:0,columnOffset:0});
    assert.equal(item.anchor.width,initial.width);
    assert.equal(item.anchor.height,initial.height);
    assert.deepEqual(reopened.readPreviewResource(item.resourceId).bytes,Buffer.from(initialPng,'base64'));
  });
  test('XLSX-E232 projects updated values, cell formatting and selected graphics through the reopened native camera reference',()=>{
    const active=details(reopened,item.camera.source);
    assert.equal(at(active,'C3').value,'11.0');
    assert.equal(at(active,'C4').value,'22.0');
    assert.equal(at(active,'C4').style.backgroundColor,'#F2CF7F');
    assert.deepEqual(active.cameraDrawings,initial.cameraDrawings);
  });
  mkdirSync(output,{recursive:true});
  writeFileSync(join(output,cameraFixture),saved);
}

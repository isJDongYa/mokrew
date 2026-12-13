import assert from 'node:assert/strict';
import { readFileSync, writeFileSync, mkdirSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { unzipSync, zipSync } from 'fflate';
import { createDocxDocumentSession as open } from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/session.js';
import { readDocxAgentView } from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/ast/agentView.js';

const input = join(resolve(process.argv[2] ?? process.env.MOKREW_TEST1_DIR), '__echoink_document_fixtures__', 'docx');
const output = process.argv[3] && resolve(process.argv[3]);
function artifact(name, value) {
  if (!output) return;
  mkdirSync(output, { recursive: true });
  writeFileSync(join(output, name), name.endsWith('.json') ? JSON.stringify(value, null, 2) : value);
}
const read=(session,selector)=>readDocxAgentView(session.ast(),selector).word;
const source=name=>readFileSync(join(input,name));

test('DOCX-K-060 resolve equal rId9 relative to the owning part and isolate three picture references',()=>{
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
  const s=open(name,Buffer.from(zipSync(parts)));
  const before=s.ast();
  const replacement=source('docx-87-fallback-certificate.png');
  const original=parts['word/media/image1.png'];
  const verify=(session,changed)=>{
    const paths=session.ast().container.relationshipSets.flatMap(group=>group.relationships
      .filter(e=>e.id==='rId9').map(e=>[group.relationshipPart,e.resolvedTarget]));
    assert.deepEqual(paths.sort(),[[relpath,'word/media/image1.png'],['word/_rels/header1.xml.rels',resource]].sort());
    const images=read(session,{scope:'drawings'}).items;
    assert.equal(images.length,3);
    for (const [id,owner,bytes] of [['1','word/document.xml',changed?replacement:original],
      ['2','word/document.xml',original],['98',header,file]]){
      const image=images.find(item=>item.id===id);
      assert.equal(image.partPath,owner);
      assert.ok(Buffer.from(session.readPreviewResource(image.resourceId).bytes).equals(bytes));
    }
    return images.map(({id,resourceId,partPath})=>({id,resourceId,partPath}));
  };
  const initial=verify(s,false);
  s.apply({kind:'word.replaceImage',drawingId:'1',fileName:'certificate.png',mimeType:'image/png',base64:replacement.toString('base64')});
  const live=verify(s,true);
  s.undo(); assert.strictEqual(s.ast(),before);verify(s,false);
  s.redo(); verify(s,true);
  const saved=s.save(),cold=open(name,saved),after=unzipSync(saved);
  assert.deepEqual(verify(cold,true),live);
  for(const p of [header,resource,'word/_rels/header1.xml.rels'])assert.ok(Buffer.from(after[p]).equals(parts[p]));
  artifact('23-owners.json',{initial,live});
  artifact('23-owners.docx',saved);
  s.close();cold.close();
});

test('DOCX-K-061 preserve identity, profile and macro payload independently of filename',()=>{
  const rows=[];
  for(const [original,alias,identity,extension] of [
    ['docx-37-canal-service-notice-strict.docx','notice.dotx','document','.docx'],
    ['docx-41-identity.dotx','letter.docx','template','.dotx'],
    ['docx-41-identity.dotm','letter.docm','macroTemplate','.dotm'],
    ['docx-41-identity.docm','letter.docx','macroDocument','.docm'],
  ]){
    const bytes=source(original),parts=unzipSync(bytes);
    const mislabeled=open(alias,bytes);
    const info=mislabeled.preview().wordPackage;
    assert.equal(info.identity,identity);
    assert.equal(info.expectedExtension,extension);
    assert.equal(info.extensionMismatch,true);
    mislabeled.close();
    const s=open(original,bytes),root=s.ast();
    const profile=read(s,{scope:'package'}).standard.profile;
    assert.equal(profile,original.includes('-37-')?'strict':'transitional');
    assert.equal(root.container.identity,identity);
    s.apply({kind:'word.insertParagraph',text:'留存格式身份'});
    s.undo();assert.strictEqual(s.ast(),root);
    s.redo();
    const saved=s.save(),cold=open(original,saved),result=unzipSync(saved);
    assert.equal(cold.ast().mainPart.path,root.mainPart.path);
    assert.equal(cold.ast().container.identity,identity);
    assert.equal(read(cold,{scope:'package'}).standard.profile,profile);
    assert.ok(cold.ast().word.blocks.some(b=>b.text==='留存格式身份'));
    const bins=Object.keys(parts).filter(p=>p.endsWith('.bin'));
    if(identity==='macroDocument')assert.ok(bins.includes('word/vbaProject.bin'));
    for(const key of bins)assert.deepEqual(result[key],parts[key]);
    rows.push({original,alias,identity,extension,profile,bins});
    artifact('identity-'+original,saved);
    cold.close();s.close();
  }
  artifact('extensions.json',rows);
});

test('DOCX-K-062 aliases retain a single DrawingML choice and its unused VML fallback on 75',()=>{
  const name='docx-75-gantry-word-group.docx',bytes=source(name),parts=unzipSync(bytes),path='word/document.xml';
  const xml=Buffer.from(parts[path]).toString();
  const alias=xml.replaceAll('xmlns:w=','xmlns:primary=').replace(/\bw:/gu,'primary:');
  assert.notEqual(alias,xml);
  const choice=text=>text.match(/<mc:AlternateContent\b[^>]*>[\s\S]*?<\/mc:AlternateContent>/u)?.[0];
  assert.match(choice(alias),/<wp:docPr id="75"/u);
  assert.match(choice(alias),/<v:shape id="original-group-preview"/u);
  parts[path]=Buffer.from(alias);
  const normal=open(name,bytes),s=open(name,Buffer.from(zipSync(parts)));
  const paragraphs=session=>session.ast().word.blocks.filter(b=>b.type==='paragraph');
  const check=session=>{
    const items=read(session,{scope:'drawings'}).items;
    assert.deepEqual(items.map(item=>item.id),['75']);
    assert.equal(session.ast().word.blocks.filter(b=>b.drawingId).length,1);
    return paragraphs(session).map(p=>p.text);
  };
  const before=check(normal);
  assert.deepEqual(check(s),before);
  const original=s.ast(),p=paragraphs(s)[1],expected=[...before];
  expected[1]=p.text.slice(0,1)+'旁'+p.text.slice(2);
  s.apply({kind:'word.editTextSelection',paragraphId:p.id,startOffset:1,endOffset:2,text:'旁'});
  assert.deepEqual(check(s),expected);
  s.undo();assert.strictEqual(s.ast(),original);assert.deepEqual(check(s),before);
  s.redo();
  const saved=s.save(),cold=open(name,saved);
  assert.deepEqual(check(cold),expected);
  const changed=Buffer.from(unzipSync(saved)[path]).toString();
  assert.equal(choice(changed),choice(alias));
  artifact('75-both-branches.docx',saved);
  normal.close();s.close();cold.close();
});
import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';

const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pdf');
const output = resolve(process.argv[3] ?? 'dist/test-results/pdf-type1');
const compiled = resolve(process.env.MOKREW_PDF_NATIVE_PACKAGE ?? 'dist/tree/node_modules/@mokrew/growth.document.pdf');
const mod = name => import(pathToFileURL(join(compiled,'dist/engine/pdfRuntime',name)).href);
const { createPdf2DocumentSession } = await mod('editing/pdfDocumentSession.js');
const { readPdfDocumentModel } = await mod('pdfEngine.js');
const { inspectSelectedPdfProfile } = await mod('document/pdfSelectedProfileInspection.js');
const { parsePdfType1 } = await mod('font/pdfType1.js');
mkdirSync(output,{recursive:true});

const pypdf = `
from json import dumps
from sys import argv
from hashlib import sha256
from pypdf import PdfReader
reader=PdfReader(argv[1],strict=True)
fonts=reader.pages[0]['/Resources']['/Font']
for ref in fonts.values():
    f=ref.get_object()
    d=f.get('/FontDescriptor')
    if d is not None and d.get_object().get('/FontFile') is not None:
        program=d.get_object()['/FontFile']
        raw=program.get_data()
        open(argv[2],'wb').write(raw)
        print(dumps(dict(font=f['/BaseFont'],subtype=f['/Subtype'],lengths=[int(program[key]) for key in ('/Length1','/Length2','/Length3')],sha256=sha256(raw).hexdigest())))
        break
`;
function inspect(file, basename) {
  const command=process.env.MOKREW_PDF_COMPARE_PYTHON ?? 'python3';
  const fontPath=join(output,basename+'.bin');
  const result=spawnSync(command,['-c',pypdf,file,fontPath],{ encoding:'utf8', timeout:30_000 });
  assert.equal(result.status,0,result.stderr || result.error?.message);
  writeFileSync(join(output,basename+'.json'),result.stdout);
  return { header:JSON.parse(result.stdout), bytes:readFileSync(fontPath) };
}
function raster(file, name) {
  const target=join(output,name);
  const result=spawnSync('pdftoppm',['-r','72','-f','1','-l','1','-singlefile','-png',file,target]);
  assert.equal(result.status,0,String(result.stderr));
  return readFileSync(target+'.png');
}

test('PDF-P204 renders the native outlines from an encrypted Type 1 FontFile and preserves the program after saving and reopening', async () => {
  const source=join(fixtures,'pdf-63-legacy-type1-outline-font.pdf');
  const bytes=readFileSync(source);
  const namedFont=inspect(source,'raw-type1-before');
  const { header }=namedFont;
  assert.equal(header.font,'/DarkGardenMK');
  assert.equal(header.subtype,'/Type1');
  assert.equal(namedFont.bytes.length,header.lengths.reduce((a,b)=>a+b,0));
  const font=parsePdfType1(namedFont.bytes,...header.lengths.slice(0,2));
  assert.ok(font);
  assert.ok(font.glyphPath(font.glyphIndexForGlyphName('T')).some(command=>command.type==='curveTo'));
  assert.deepEqual(font.glyphPath(font.glyphIndexForGlyphName('space')),[]);
  const session=createPdf2DocumentSession(source,bytes);
  const assertModel=async (name, opened) => {
    const model=await readPdfDocumentModel(name,opened.ast().model,{pageLimit:1,textGeometry:true});
    assert.deepEqual(model.pages[0].textItems.slice(0,2).map(item=>[item.text,item.fontSource,item.glyphOutlineStatus]),[
      ['TYPE ONE','embedded','rendered'],['Harbor Glyphs','embedded','rendered'],
    ]);
    assert.deepEqual(model.pages[0].renderOps.filter(op=>op.type==='showGlyphRun').map(op=>op.glyphs.length/7).slice(0,2),[7,12]);
    const profile=await inspectSelectedPdfProfile(opened.ast().model,'PDF/A-4');
    assert.ok(profile.fonts.some(item=>item.name.includes('DarkGarden') && item.embedded));
    return model.pages[0].renderOps;
  };
  const before=await assertModel(source,session);
  session.apply({kind:'pdf.setCatalogMetadata',language:'en-GB'});
  const saved=session.save();
  assert.deepEqual(saved.subarray(0,bytes.length),bytes);
  const target=join(output,'pdf-63-type1-native-reopened.pdf');
  writeFileSync(target,saved);
  session.close();
  const reopened=createPdf2DocumentSession(target,readFileSync(target));
  assert.deepEqual(await assertModel(target,reopened),before);
  assert.deepEqual(inspect(target,'raw-type1-after'),namedFont);
  assert.deepEqual(raster(target,'type1-after'),raster(source,'type1-before'));
  reopened.close();
});

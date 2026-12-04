import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';
import { createCanvas, loadImage } from '@napi-rs/canvas';

const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pdf');
const output = resolve(process.argv[3] ?? 'dist/test-results/pdf-x-declarations');
const compiled = resolve(process.env.MOKREW_PDF_NATIVE_PACKAGE ?? 'dist/tree/node_modules/@mokrew/growth.document.pdf');
const mod = name => import(pathToFileURL(join(compiled, 'dist/engine/pdfRuntime', name)).href);
const { createPdf2DocumentSession } = await mod('editing/pdfDocumentSession.js');
const { readPdfDocumentModel } = await mod('pdfEngine.js');
const { inspectSelectedPdfProfile } = await mod('document/pdfSelectedProfileInspection.js');
mkdirSync(output, { recursive:true });

const pypdf = `
from json import dumps
from sys import argv
from xml.etree.ElementTree import fromstring
from hashlib import sha256
from pypdf import PdfReader
reader = PdfReader(argv[1], strict=True)
values = reader.metadata or {}
legacy = values.get('/GTS_PDFXVersion')
root = reader.root_object
xmp = []
if root.get('/Metadata') is not None:
    xml = fromstring(root['/Metadata'].get_data())
    key = '{http://www.npes.org/pdfx/ns/id/}GTS_PDFXVersion'
    xmp = [node.text for node in xml.iter(key)] + [node.attrib[key] for node in xml.iter() if key in node.attrib]
intents = []
for n, obj in enumerate([root, *reader.pages]):
    for indirect in obj.get('/OutputIntents',[]):
        intent = indirect.get_object()
        if intent.get('/S') != '/GTS_PDFX':
            continue
        profile = intent.get('/DestOutputProfile')
        profile = profile.get_object() if profile is not None else None
        external = intent.get('/DestOutputProfileRef')
        external = external.get_object() if external is not None else None
        intents.append([n, intent.get('/OutputConditionIdentifier'), profile['/N'] if profile else None,
            external.get('/ProfileCS') if external else None, sha256(profile.get_data()).hexdigest() if profile else None])
spots = []
for page in reader.pages:
    for name, definition in page['/Resources'].get('/ColorSpace',{}).items():
        space = definition.get_object()
        if isinstance(space, list) and space[0] == '/Separation':
            spots.append([name, space[1], space[3].get_object().get('/C1')])
print(dumps({'legacy':legacy,'xmp':xmp,'intents':intents,'spots':spots}))
`;
function independent(file, evidence) {
  const command = process.env.MOKREW_PDF_COMPARE_PYTHON ?? 'python3';
  const result = spawnSync(command,['-c',pypdf,file],{ encoding:'utf8', timeout:30_000 });
  assert.equal(result.status,0,result.stderr || result.error?.message);
  writeFileSync(join(output,evidence + '-pypdf.json'),result.stdout);
  return JSON.parse(result.stdout);
}

async function render(file, stem) {
  const path = join(output,stem);
  const result = spawnSync('pdftoppm',['-r','72','-f','1','-l','1','-singlefile','-png',file,path]);
  assert.equal(result.status,0,String(result.stderr));
  const image = await loadImage(path + '.png');
  const context = createCanvas(image.width,image.height).getContext('2d');
  context.drawImage(image,0,0);
  return context;
}

const examples = [
  ['comparison-43-legacy-pdfx-info.pdf','PDF/X-1a:2003','document-info'],
  ['comparison-43-external-press-identifiers.pdf','PDF/X-4p','xmp'],
  ['comparison-53-pdfx6n-page-output-intents.pdf','PDF/X-6n','xmp'],
  ['comparison-53-pdfx4-spot-ink-output-intent.pdf','PDF/X-4','xmp'],
];
for (const [fixture,label,source] of examples) {
  test('PDF-V019 independent PDF/X parser recognises '+label+' on disk and after native save', async () => {
    const stem = fixture.slice(0,-4);
    const path = join(fixtures,fixture);
    const initial = readFileSync(path);
    const original = createPdf2DocumentSession(path,initial);
    const compare = async (file,session,suffix) => {
      const independentlyRead = independent(file,stem+suffix);
      const native = await readPdfDocumentModel(file,session.ast().model,{ pageLimit:1 });
      assert.equal(source==='xmp' ? independentlyRead.xmp[0] : independentlyRead.legacy,label);
      assert.deepEqual(native.profileDeclarations.find(item=>item.family==='PDF/X'),{family:'PDF/X',label,source});
      const nativeIntents = native.outputIntents.filter(intent=>intent.subtype==='GTS_PDFX').map(intent=>[
        intent.pageNumber ?? 0, intent.outputConditionIdentifier, intent.destinationOutputProfile?.colorComponents ?? null,
        intent.externalProfile?.colorSpace ?? null,
      ]);
      assert.deepEqual(nativeIntents,independentlyRead.intents.map(row=>row.slice(0,4)));
      return independentlyRead;
    };
    const expected = await compare(path,original,'-before');
    original.apply({kind:'pdf.setCatalogMetadata',language:'en-GB'});
    const target = join(output,stem+'-native-reopened.pdf');
    const saved = original.save();
    assert.deepEqual(saved.subarray(0,initial.length),initial);
    writeFileSync(target,saved);
    original.close();
    const reopened = createPdf2DocumentSession(target,readFileSync(target));
    const actual = await compare(target,reopened,'-after');
    assert.deepEqual(actual,expected);
    const before = await render(path,stem+'-before');
    const after = await render(target,stem+'-after');
    assert.deepEqual(after.getImageData(0,0,after.canvas.width,after.canvas.height).data,
      before.getImageData(0,0,before.canvas.width,before.canvas.height).data);
    if (fixture.includes('spot-ink')) {
      assert.deepEqual(actual.spots,[['/HarborInk','/Harbor Blue',[0.12,0.42,0.65]]]);
      const proof = await inspectSelectedPdfProfile(reopened.ast().model,'PDF/X-4');
      assert.deepEqual(proof.checks.map(check=>check.passed),[true,true,true]);
      assert.equal(proof.profiles[0].color,'RGB');
      const bitmap = [81,205,334].map(x=>[...after.getImageData(x,160,1,1).data]);
      assert.deepEqual(bitmap,[[31,107,166,255],[143,181,210,255],[255,255,255,255]]);
      const native = await readPdfDocumentModel(target,reopened.ast().model,{pageLimit:1});
      const tints = native.pages[0].renderOps.filter(op=>op.type==='setFillColor').slice(-3)
        .map(op=>op.color.map(channel=>Math.round(channel*255)));
      assert.deepEqual(tints,bitmap.map(row=>row.slice(0,3)));
    }
    reopened.close();
  });
}

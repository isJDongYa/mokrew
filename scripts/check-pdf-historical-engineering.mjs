import assert from 'node:assert/strict';
import {spawn,spawnSync} from 'node:child_process';
import {createHash} from 'node:crypto';
import {existsSync,mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {test} from 'node:test';
import {pathToFileURL} from 'node:url';
import {createCanvas,DOMMatrix,Image} from '@napi-rs/canvas';

const fixtures=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf');
const output=resolve(process.argv[3]??'dist/test-results/pdf-historical-engineering');
const packages=resolve(process.env.MOKREW_OFFICE_NATIVE_PACKAGES??'dist/tree/node_modules/@mokrew');
const {create}=await import(pathToFileURL(join(packages,'growth.document.pdf/dist/format.js')).href);
const fixture='comparison-92-historical-2008-pdf-e-ashtray.pdf';
const originalHash='1a4172036edad09d13128920fe79b31f437421b0f5997b98c536662235563cd7';
const modelHash='cbfc9430cd6269f995f344a41be22faef2cddf94fe39097a79d6e845876d94ac';
const posterHash='1b78d788c6bf0269705df9901c4130558696a3009dee45542a0d4283236b6e0c';
const signal=new AbortController().signal;
const opened=(id,bytes)=>({id,name:fixture,bytes,history:[],cursor:0,cleanCursor:0});
const oracle=`
from hashlib import sha256
from json import dumps
from sys import argv
from pypdf import PdfReader
result=[]
for path in argv[1:]:
    pdf=PdfReader(path)
    page=pdf.pages[0]
    annot=page['/Annots'][0].get_object()
    u3d=annot['/3DD']
    views=u3d['/VA']
    assert u3d.get_data().startswith(b'U3D\\x00')
    poster=annot['/AP']['/N']
    poster_image=next(iter(poster['/Resources']['/XObject'].values())).get_object()
    result.append({'language':pdf.trailer['/Root'].get('/Lang'),'source':pdf.metadata['/Producer'],
        'creation':pdf.metadata['/CreationDate'],'xmp':sha256(pdf.trailer['/Root']['/Metadata'].get_data()).hexdigest(),
        'engineering':sha256(u3d.get_data()).hexdigest(),'poster':sha256(poster.get_data()).hexdigest(),
        'posterImage':sha256(poster_image.get_data()).hexdigest(),'camera':list(annot['/3DV']['/C2W']),
        'views':[v.get_object()['/XN'] for v in views], 'geometry':list(annot['/Rect'])})
print(dumps(result,ensure_ascii=False))
`;
const points=[[.42,.30],[.45,.43],[.50,.56],[.62,.60],[.76,.64],[.56,.70]];
function sample(buffer) {
  const image=new Image();
  image.src=buffer;
  const page=createCanvas(image.width,image.height);
  const ctx=page.getContext('2d');
  ctx.drawImage(image,0,0);
  return points.map(([x,y])=>Array.from(ctx.getImageData(Math.floor(x*image.width),Math.floor(y*image.height),1,1).data));
}

test('PDF-V039 matches the original 2008 engineering appearance and preserves its real model after a native save',async()=>{
  mkdirSync(output,{recursive:true});
  const source=join(fixtures,fixture);
  const original=readFileSync(source);
  assert.equal(createHash('sha256').update(original).digest('hex'),originalHash);
  const pdf=create({context:async()=>({createCanvas,DOMMatrix,Image})},{existsSync,readFileSync},{spawn});
  await pdf.open(opened('source',original));
  const review=await pdf.project('source',{view:'workbench',page:1},signal);
  assert.deepEqual(review.profileDeclarations,[{family:'PDF/E',label:'PDF/E-1',source:'xmp'}]);
  const annotation=review.pages[0].annotations[0];
  assert.equal(annotation.specialized.asset.format,'U3D');
  assert.equal(annotation.specialized.views.length,5);
  const before=Buffer.from((await pdf.render('source',1,signal)).bytes);
  assert.deepEqual(sample(before).map(([r])=>r),[255,0,0,0,255,255]);
  pdf.apply('source',{kind:'pdf.setCatalogMetadata',language:'fr-FR'});
  const saved=join(output,'historical-2008-engineering-native-reopened.pdf');
  writeFileSync(saved,await pdf.serialize('source',false));
  await pdf.open(opened('reopened',readFileSync(saved)));
  const after=Buffer.from((await pdf.render('reopened',1,signal)).bytes);
  assert.deepEqual(after,before);
  writeFileSync(join(output,'historical-2008-original-native-appearance.png'),after);
  const checked=spawnSync(process.env.MOKREW_PDF_COMPARE_PYTHON??'python3',['-c',oracle,source,saved],{encoding:'utf8',timeout:15_000});
  assert.equal(checked.status,0,checked.stderr||checked.error?.message);
  writeFileSync(join(output,'independent-pypdf-engineering-objects.json'),checked.stdout);
  const [actual,restored]=JSON.parse(checked.stdout);
  assert.equal(actual.engineering,modelHash);
  assert.equal(actual.poster,posterHash);
  assert.equal(actual.source,'Acrobat Distiller 9.0.0 (Macintosh)');
  assert.equal(actual.creation,'D:20080521155557Z');
  assert.deepEqual(restored,{...actual,language:'fr-FR'});
  const out=join(output,'historical-2008-poppler-appearance');
  const observed=spawnSync('pdftoppm',['-f','1','-l','1','-scale-to','840','-png','-singlefile',source,out],
    {encoding:'utf8',timeout:15_000});
  assert.equal(observed.status,0,observed.stderr||observed.error?.message);
  assert.deepEqual(sample(readFileSync(out+'.png')),sample(before));
  await pdf.release();
});

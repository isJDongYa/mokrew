import assert from 'node:assert/strict';
import {spawn,spawnSync} from 'node:child_process';
import {existsSync,mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {test} from 'node:test';
import {pathToFileURL} from 'node:url';
import {createCanvas,DOMMatrix,Image} from '@napi-rs/canvas';

const fixtures=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf');
const output=resolve(process.argv[3]??'dist/test-results/pdf-pptx-conversion');
const packages=resolve(process.env.MOKREW_OFFICE_NATIVE_PACKAGES??'dist/tree/node_modules/@mokrew');
const imported=(name,part)=>import(pathToFileURL(join(packages,name,'dist',part+'.js')).href);
const [{create:pdfDriver},{create:pptxDriver},{createBlankPptx},{convertPdfToPptx}]=await Promise.all([
  imported('growth.document.pdf','format'),imported('growth.document.pptx','format'),imported('growth.document.pptx','blank'),
  imported('growth.documents','pdfPptxConversion'),
]);
mkdirSync(output,{recursive:true});
const sourceFile='pdf-82-mixed-page-powerpoint-conversion.pdf';
const wanted='pdf-82-native-converted.pptx';
const oracle=`
from hashlib import sha256
from io import BytesIO
from json import dumps
import posixpath
from sys import argv
from xml.etree.ElementTree import fromstring
from zipfile import ZipFile
from PIL import Image
ns={'p':'http://schemas.openxmlformats.org/presentationml/2006/main','a':'http://schemas.openxmlformats.org/drawingml/2006/main',
    'r':'http://schemas.openxmlformats.org/officeDocument/2006/relationships'}
with ZipFile(argv[1]) as deck:
    root=fromstring(deck.read('ppt/presentation.xml'))
    deck_size=root.find('./p:sldSz',ns)
    slides=[]
    relationships={rel.attrib['Id']:rel.attrib['Target'] for rel in fromstring(deck.read('ppt/_rels/presentation.xml.rels'))}
    for slide_id in root.findall('./p:sldIdLst/p:sldId',ns):
        part=posixpath.normpath('ppt/'+relationships[slide_id.attrib['{'+ns['r']+'}id']])
        folder,name=posixpath.split(part)
        slide=fromstring(deck.read(part))
        picture=slide.find('./p:cSld/p:spTree/p:pic',ns)
        assert picture is not None
        dest=picture.find('./p:blipFill/a:blip',ns).attrib['{'+ns['r']+'}embed']
        targets={r.attrib['Id']:r.attrib['Target'] for r in fromstring(deck.read(posixpath.join(folder,'_rels',name+'.rels')))}
        bitmap=deck.read(posixpath.normpath(posixpath.join(folder,targets[dest])))
        loc=picture.find('./p:spPr/a:xfrm/a:off',ns).attrib
        ext=picture.find('./p:spPr/a:xfrm/a:ext',ns).attrib
        with Image.open(BytesIO(bitmap)) as image:
            px=image.convert('RGB').getpixel((image.width//2,image.height*3//4))
            blank=image.convert('RGB').crop((0,0,image.width,round(image.height*.16)))
            assert len(blank.getcolors() or [])==1
        text=[label.text for label in slide.findall('./p:cSld/p:spTree/p:sp/p:txBody/a:p/a:r/a:t',ns)]
        slides.append({'bounds':[int(loc['x']),int(loc['y']),int(ext['cx']),int(ext['cy'])],
            'bitmapSha256':sha256(bitmap).hexdigest(),'pixel':px,'text':text})
print(dumps({'size':[int(deck_size.attrib['cx']),int(deck_size.attrib['cy'])],'slides':slides}))
`;
const signal=new AbortController().signal;
const open=(id,name,bytes)=>({id,name,bytes,history:[],cursor:0,cleanCursor:0});
function independent(file) {
  const python=process.env.MOKREW_PDF_COMPARE_PYTHON??'python3';
  const result=spawnSync(python,['-c',oracle,file],{encoding:'utf8',timeout:15_000});
  assert.equal(result.status,0,result.stderr||result.error?.message);
  writeFileSync(join(output,'native-slide-layout-and-media.json'),result.stdout);
  return JSON.parse(result.stdout);
}

test('PDF-E215 previews exactly the reopened native PPTX slide shapes and aspect-ratio-preserved PDF page images',async()=>{
  const pdf=pdfDriver({context:async()=>({createCanvas,DOMMatrix,Image})},{existsSync,readFileSync},{spawn});
  const pptx=pptxDriver();
  const bytes=readFileSync(join(fixtures,sourceFile));
  await pdf.open(open('pdf',sourceFile,bytes));
  pdf.apply('pdf',{kind:'pdf.setCatalogMetadata',language:'en-GB'});
  const edited=Buffer.from(await pdf.serialize('pdf',false));
  const editedPath=join(output,'pdf-82-native-source-reopened.pdf');
  writeFileSync(editedPath,edited);
  await pdf.open(open('reopened',sourceFile,readFileSync(editedPath)));
  await assert.rejects(()=>convertPdfToPptx(pdf,'reopened',pptx,createBlankPptx(),wanted,[3],signal),/有效 PDF/u);
  const converted=await convertPdfToPptx(pdf,'reopened',pptx,createBlankPptx(),wanted,[1,2],signal);
  assert.deepEqual(converted.dimensions,{width:4826000,height:6350000});
  assert.deepEqual(converted.slides.map(slide=>[slide.page,slide.bounds]),[[1,{x:0,y:0,width:4826000,height:6350000}],
    [2,{x:0,y:1643673,width:4826000,height:3062654}]]);
  for(const slide of converted.slides) {
    assert.equal(slide.editableLabels,1);
    assert.notDeepEqual(Buffer.from(slide.image.bytes),Buffer.from((await pdf.render('reopened',slide.page,signal)).bytes));
    assert.ok(slide.preview?.bytes.length);
    writeFileSync(join(output,'slide-'+slide.page+'-embedded-image.png'),slide.image.bytes);
  }
  const target=join(output,wanted);
  writeFileSync(target,converted.bytes);
  const external=independent(target);
  assert.deepEqual(external.size,[4826000,6350000]);
  assert.deepEqual(external.slides.map(slide=>slide.bounds),[[0,0,4826000,6350000],[0,1643673,4826000,3062654]]);
  assert.deepEqual(external.slides.map(slide=>slide.pixel),[[36,122,176],[184,61,92]]);
  assert.deepEqual(external.slides.map(slide=>slide.text),[['Harbor north portrait'],['Harbor south landscape']]);
  await pptx.open(open('generated',wanted,readFileSync(target)));
  for(const slide of converted.slides) {
    const rendered=await pptx.project('generated',{view:'pptx-agent-page',selector:{page:slide.page,width:1024}},signal);
    assert.deepEqual(rendered.bytes,slide.preview.bytes);
  }
  const inspected=await pptx.project('generated',{},signal);
  assert.deepEqual(inspected.presentation.slides.map(slide=>slide.elements.filter(shape=>shape.type==='image').length),[1,1]);
  const second=inspected.presentation.slides[1];
  const image=second.elements.find(shape=>shape.type==='image');
  pptx.apply('generated',{kind:'presentation.setImageTransparency',slideId:second.id,shapeId:image.id,transparency:30});
  const final=Buffer.from(await pptx.serialize('generated',false));
  writeFileSync(join(output,'pdf-82-reopened-pptx-edited.pptx'),final);
  await pptx.open(open('re-edited',wanted,final));
  const altered=(await pptx.project('re-edited',{},signal)).presentation.slides[1].elements[0];
  assert.equal(altered.transparency,30);
  assert.deepEqual(Buffer.from(await pdf.serialize('reopened',true)),edited);
  await pdf.release();
  await pptx.release();
});

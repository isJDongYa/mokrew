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
import {pdfDriver, documentSource} from './support/format-driver.mjs';
import assert from 'node:assert/strict';
import {execFileSync, spawnSync} from 'node:child_process';
import {readFileSync, writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {test} from 'node:test';

import {overprintFixture, buildOverprintFixture, width, height, points} from '../pdf-overprint-fixture.mjs';
import {canvas} from './support/raster.mjs';
import {engine, fixtures, out as output, sample, sha, verifier, parse, compile} from './support/runtime.mjs';
import {exercise, ref} from './support/standard-session.mjs';
import {verify} from './support/standard-verify.mjs';
import {compareInks, renderInkComparison} from './support/ink-comparison.mjs';

const { createCanvas, Image, DOMMatrix, loadImage } = canvas;
const cli = process.env.MOKREW_MUTOOL;
const { decodePdfStreamData } = await engine('filters/pdfFilters');
const { applyPdfDocumentAstMutation: apply, readPdfAstContentStream: content,
  replacePdfContentStreamAstNodes: replace } = await engine('document/pdfDocumentAst');
const { parsePdfContentStreamAst: program } = await engine('content/pdfContentStream');

const named='pdf-core-mokrew-k077-plates-20261214-0bb7.pdf';
const stream=body=>'<< /Length '+body.length+' >>\nstream\n'+body+'\nendstream';
const first=[
  '0 0 1 0 k 0 0 340 100 re f',
  'q /One gs /Mix cs 1 0 scn 10 20 40 60 re f 0 1 scn 60 20 40 60 re f 1 1 scn 110 20 40 60 re f Q',
  'q /One gs /Ice cs 1 scn 160 20 40 60 re f Q',
  'q /Zero gs 1 0 0 0 k 210 20 40 60 re f Q',
  'q /One gs 1 0 0 0 K 16 w 270 0 m 270 100 l S Q',
  'q /Void cs 1 scn 290 20 40 60 re f Q',
].join('\n');
function buildPlates(input){
  const embedded=input.toString('latin1').split('\n8 0 obj\n')[1]?.split('\nendobj\n')[0];
  assert.ok(embedded?.startsWith('<< /N 4'));
  const objects=[
    '<< /Type /Catalog /Pages 2 0 R /OutputIntents [9 0 R] >>',
    '<< /Type /Pages /Count 2 /Kids [3 0 R 10 0 R] /MediaBox [0 0 340 100] /Resources << '+
      '/ExtGState << /One 5 0 R /Zero 6 0 R /Blend << /BM /Multiply >> >> /ColorSpace << '+
      '/Mix [/DeviceN [/Ocean /Rose] /DeviceCMYK 7 0 R] /Ice [/Separation /Ice /DeviceRGB 12 0 R] '+
      '/Void [/Separation /None /DeviceRGB 12 0 R] >> >> >>',
    '<< /Type /Page /Parent 2 0 R /Contents 4 0 R >>',stream(first),
    '<< /Type /ExtGState /OP true /op true /OPM 1 >>',
    '<< /Type /ExtGState /OP true /op true /OPM 0 >>',
    '<< /FunctionType 4 /Domain [0 1 0 1] /Range [0 1 0 1 0 1 0 1] /Length 7 >>\nstream\n{ 0 0 }\nendstream',embedded,
    '<< /Type /OutputIntent /S /GTS_PDFX /OutputConditionIdentifier (Process plus three spots) /DestOutputProfile 8 0 R >>',
    '<< /Type /Page /Parent 2 0 R /Contents 11 0 R >>',stream('q /Blend gs 0 0 1 0 k 10 20 40 60 re f Q'),
    '<< /FunctionType 2 /Domain [0 1] /C0 [1 1 1] /C1 [0 1 1] /N 1 >>',
  ];
  let pdf='%PDF-1.7\n%\xe2\xe3\xcf\xd3\n',entries='0000000000 65535 f \n';
  for(const [i,value] of objects.entries()){
    entries+=String(pdf.length).padStart(10,'0')+' 00000 n \n';
    pdf+=i+1+' 0 obj\n'+value+'\nendobj\n';
  }
  const count=objects.length+1;
  return Buffer.from(pdf+'xref\n0 '+count+'\n'+entries+'trailer\n<< /Root 1 0 R /Size '+count+' >>\nstartxref\n'+pdf.length+'\n%%EOF\n','latin1');
}

const intent='output-intent:9:0';
const blocked=()=>{throw new Error('The PDF engine must not spawn an external proofer')};
const make=()=>pdfDriver({spawn:blocked});

function assertOverprinted(values) {
  const [cyan,green,red,yellow]=values;
  assert.ok(cyan[0]<45 && cyan[1]>200 && cyan[2]>220,JSON.stringify(values));
  assert.ok(green[0]<45 && green[1]>200 && green[2]<55,JSON.stringify(values));
  assert.ok(red[0]>190 && red[1]<90 && red[2]<55,JSON.stringify(values));
  assert.ok(yellow[0]>210 && yellow[1]>210 && yellow[2]<55,JSON.stringify(values));
}
async function sampleOverprint(png) {
  const image=await loadImage(png);
  const canvas=createCanvas(image.width,image.height),context=canvas.getContext('2d');
  context.drawImage(image,0,0);
  return Object.values(points).map(([x,y])=>[...context.getImageData(Math.floor(x*image.width/width),Math.floor((height-y)*image.height/height),1,1).data]);
}

test('Generate a four-channel press profile, embed it and proof native overprint output',async()=>{
  const profile=join(output,'process.icc');
  verify('press-profile',profile,'cmyk');
  const icc=readFileSync(profile);
  assert.equal(icc.toString('ascii',16,20),'CMYK');
  const bytes=buildOverprintFixture(icc);
  writeFileSync(join(output,'generated-process.pdf'),bytes);
  const source=parse(bytes).model.resolve(ref(8));
  assert.deepEqual(decodePdfStreamData(source.data,source.dict),icc);
  const driver=make();
  await driver.open(documentSource('proof',overprintFixture,bytes));
  try {
    const state=await driver.project('proof',{view:'output-proof',outputIntent:intent,page:1,overprint:true});
    assert.equal(state.engine,'mokrew');
    assert.equal(state.profile.id,intent);
    const pixels=Buffer.from(state.image,'base64');
    writeFileSync(join(output,'generated-process.png'),pixels);
    assertOverprinted(await sampleOverprint(pixels));
  } finally {
    await driver.close('proof');
  }
});

test('PDF-K-077 native process and spot inks from the current AST, without spawning a PDF tool',async()=>{
  const path=join(fixtures,overprintFixture);
  const bytes=sample(overprintFixture);
  const parsed=parse(bytes).model;
  const sourceIcc=parsed.resolve(ref(8));
  const icc=decodePdfStreamData(sourceIcc.data,sourceIcc.dict);
  assert.deepEqual(bytes,buildOverprintFixture(icc));
  const driver=make();
  const doc=(id,bytes)=>documentSource(id,overprintFixture,bytes);
  await driver.open(doc('source',bytes));
  assert.equal((await driver.project('source',{view:'output-proof-options'})).available,true);
  const render=async id=>{
    const state=await driver.project(id,{view:'output-proof',outputIntent:intent,page:1,overprint:true});
    assert.equal(state.profile.id,intent);
    assert.equal(state.overprint,true);
    assert.equal(state.engine,'mokrew');
    assert.deepEqual(state.colorants,['Cyan','Magenta','Yellow','Black','EchoMagentaInk']);
    return Buffer.from(state.image,'base64');
  };
  const before=await render('source');
  const plates={};
  for(const colorant of ['Cyan','Magenta','Yellow','Black','EchoMagentaInk']){
    const state=await driver.project('source',{view:'output-proof',outputIntent:intent,page:1,overprint:true,colorant});
    plates[colorant]=(await sampleOverprint(Buffer.from(state.image,'base64'))).map(rgba=>rgba[0]);
  }
  assert.deepEqual(plates,{Cyan:[0,0,255,255],Magenta:[255,255,255,255],Yellow:[255,0,0,0],
    Black:[255,255,255,255],EchoMagentaInk:[255,255,0,255]});
  writeFileSync(join(output,'process-plates.json'),JSON.stringify(plates));
  const screen=await driver.project('source',{view:'output-proof',outputIntent:intent,page:1});
  const normal=await sampleOverprint(Buffer.from(screen.image,'base64'));
  assert.deepEqual(normal[0],normal[1]);
  assert.ok(normal[2][2]>150);
  assertOverprinted(await sampleOverprint(before));
  writeFileSync(join(output,'pdf-78-mokrew-overprint.png'),before);
  await assert.rejects(driver.project('source',{view:'output-proof',outputIntent:'output-intent:10:0',page:1,overprint:true}),/no supported embedded ICC/u);
  driver.apply('source',{operation:'appendText',pageNumber:1,x:30,y:164,fontSize:12,text:'Pending native proof'});
  const pending=await render('source');
  assert.notDeepEqual(pending,before,'proof sees unsaved native changes');
  assert.equal(driver.undo('source'),true);
  assert.deepEqual(await render('source'),before);
  assert.equal(driver.redo('source'),true);
  assert.deepEqual(await render('source'),pending);
  const revised=Buffer.from(await driver.serialize('source',false));
  assert.deepEqual(revised.subarray(0,bytes.length),bytes);
  const saved=join(output,'pdf-78-native-overprint-saved-reopened.pdf');
  writeFileSync(saved,revised);
  assert.deepEqual(readFileSync(path),bytes);
  driver.close('source');
  await driver.open(doc('saved',readFileSync(saved)));
  const reopened=await render('saved');
  assert.deepEqual(reopened,pending);
  assert.deepEqual(icc,decodePdfStreamData(parse(revised).model.resolve(ref(8)).data,sourceIcc.dict));
  assertOverprinted(await sampleOverprint(reopened));
  writeFileSync(join(output,'pdf-78-mokrew-overprint-reopened.png'),reopened);
  await driver.release();
});

test('PDF-K-077 process, DeviceN, RGB alternate, stroke OPM and None by individual plate and composite',async()=>{
  const driver=make(),bytes=sample(named);
  assert.deepEqual(bytes,buildPlates(sample(overprintFixture)));
  await driver.open({id:'named',name:named,bytes,history:[],cursor:0,cleanCursor:0});
  const proof=(colorant,page=1)=>driver.project('named',{view:'output-proof',outputIntent:intent,page,overprint:true,colorant});
  const expected={Cyan:[4,5],Magenta:[],Yellow:[0,1,2,3,5,6],Black:[],Ocean:[0,2],Rose:[1,2],Ice:[3]};
  const colors=[[0,255,0],[255,0,0],[0,0,0],[0,255,0],[0,255,255],[0,255,0],[255,255,0]];
  const report={};
  for(const name of [undefined,...Object.keys(expected)]){
    const state=await proof(name);
    assert.equal(state.engine,'mokrew');
    assert.deepEqual(state.colorants,Object.keys(expected));
    const image=await loadImage(Buffer.from(state.image,'base64'));
    const context=createCanvas(image.width,image.height).getContext('2d');
    context.drawImage(image,0,0);
    const samples=[30,80,130,180,230,270,310].map(x=>Array.from(context.getImageData(x*2,100,1,1).data).slice(0,3));
    report[name??'composite']=samples;
    assert.deepEqual(samples,name?colors.map((_,i)=>Array(3).fill(expected[name].includes(i)?0:255)):colors,name);
  }
  await assert.rejects(proof('absent'),/重新选择色版/u);
  await assert.rejects(proof(undefined,2),/非普通混合模式/u);
  await driver.release();
  writeFileSync(join(output,'ink-plates.json'),JSON.stringify(report));
});

test('PDF-K-077 independent renderer only cross-checks native files and sampled inks',{skip:!cli},async()=>{
  // The comparison executable belongs solely to this independent witness.
  const probe=spawnSync(cli,['-v'],{encoding:'utf8',timeout:5000});
  assert.equal(probe.status,0);
  const version=probe.stdout+probe.stderr;
  const match=/^mutool version (\d+\.\d+\.\d+)\b/imu.exec(version);
  assert.ok(match,version);
  const tool={version:match[1]};
  const [v,m,p]=tool.version.split('.').map(Number);
  assert.ok(v>1 || v===1 && (m>26 || m===26 && p>=1),version);
  const path=join(fixtures,overprintFixture);
  const iccPath=join(output,'pdf-78-extracted-test-profile.icc');
  const src=parse(sample(overprintFixture)).model.resolve(ref(8));
  writeFileSync(iccPath,decodePdfStreamData(src.data,src.dict));
  const [major,minor]=tool.version.split('.').map(Number);
  const flag=major>1||minor>=28?'-M':'-O';
  const reference=(mode,file)=>execFileSync(cli,['draw','-q','-F','png','-o','-','-r','144','-w','1400','-h','1400',
    '-c','rgb','-L',flag,String(mode),'-e',iccPath,file,'1']);
  const base=await sampleOverprint(reference(0,path));
  assert.deepEqual(base[0],base[1]);
  assert.ok(base[2][2]>100);
  const saved=join(output,'pdf-78-native-overprint-saved-reopened.pdf');
  assert.match(execFileSync(cli,['draw','-q','-F','text','-o','-',saved,'1'],{encoding:'utf8'}),/Pending native proof/u);
  const observations=[];
  for(const [file,version] of [[path,''],[saved,'-reopened']]){
    const expected=await sampleOverprint(reference(1,file));
    const actual=await sampleOverprint(readFileSync(join(output,'pdf-78-mokrew-overprint'+version+'.png')));
    assertOverprinted(expected);
    const max=Math.max(...actual.flat().map((n,i)=>Math.abs(n-expected.flat()[i])));
    const base=join(output,'gs'+version);
    await renderInkComparison(file,base,['','Cyan','Magenta','Yellow','Black','EchoMagentaInk']);
    const result=JSON.parse(execFileSync(verifier,['-c',`import json,sys
from PIL import Image,ImageCms as cms
base,icc=sys.argv[1:]
positions=[(x*2,210) for x in [75,135,198,250]]
planes={}
for name in ['Cyan','Magenta','Yellow','Black','EchoMagentaInk']:
 with Image.open(base+'-1('+name+').tif') as im:planes[name]=[im.getpixel(at) for at in positions]
with Image.open(base+'-1.tif') as im:
 tf=cms.buildTransformFromOpenProfiles(cms.getOpenProfile(icc),cms.createProfile('sRGB'),'CMYK','RGB',renderingIntent=1)
 rgb=cms.applyTransform(im,tf)
 print(json.dumps(dict(plates=planes,cmyk=[im.getpixel(at) for at in positions],colors=[rgb.getpixel(at) for at in positions])))`,base,iccPath],{encoding:'utf8'}));
    assert.deepEqual(result.plates,JSON.parse(readFileSync(join(output,'process-plates.json'))));
    assert.deepEqual(result.colors,actual.map(v=>v.slice(0,3)));
    const mismatches=actual.map((rgb,i)=>rgb.some((v,c)=>Math.abs(v-expected[i][c])>12)?i:null).filter(i=>i!==null);
    observations.push({expected,actual,max,mismatches,result});
    writeFileSync(join(output,'independent-inks.json'),JSON.stringify(observations));
    // Do not hide a color difference at any unreviewed sample. The one
    // disputed spot must match all isolated plates and the embedded profile.
    if(mismatches.length){
      assert.deepEqual(mismatches,[2]);
      assert.deepEqual(expected[2],[229,36,0,255]);
      assert.deepEqual(result.cmyk[2],[0,255,255,0]);
    }
  }
  writeFileSync(join(output,'independent-inks.json'),JSON.stringify(observations));
});

test('PDF-S03-008 switch only the spot operation and compare the five individual plates',async()=>{
  const src=sample(overprintFixture),a=parse(src);
  const raw=a.model.resolve(ref(4)).data.toString('ascii');
  const off=raw.replace('/One gs /Spot cs','/Zero gs /Spot cs');
  assert.notEqual(raw,off);
  const original=content(a,ref(4));
  const changes=program(Buffer.from(off)).nodes;
  const altered=changes.map((node,i)=>[node,i]).filter(([node,i])=>node.operator==='gs'
    && node.operands[0].value!==original.nodes[i].operands[0].value);
  assert.equal(altered.length,1);
  const knockout=compile(apply(a,{contentStreams:[{ref:ref(4),ast:replace(original,changes)}]}));
  const report=[];
  for(const [mode,bytes,enabled] of [['over',src,true],['knockout',knockout,false]]){
    const id='S03-008-'+mode;
    exercise(id,{file:overprintFixture,original:sha(src),bytes},
      {operation:'appendText',pageNumber:1,x:30,y:164,fontSize:12,text:'Same spot'},
      ast=>{
        const states=content(ast,ref(4)).nodes.filter(n=>n.operator==='gs').map(n=>n.operands[0].value);
        assert.deepEqual(states,['Zero','One',enabled?'One':'Zero']);
        return {states,contents:ast.model.getPages()[0].dict.entries.Contents};
      });
    for(const suffix of ['in','out']){
      const stem=id+'-'+suffix;
      const copy=readFileSync(join(output,stem+'.pdf'));
      const driver=make();
      await driver.open({id:stem,name:overprintFixture,bytes:copy,history:[],cursor:0,cleanCursor:0});
      const plates={};
      for(const colorant of ['Cyan','Magenta','Yellow','Black','EchoMagentaInk']){
        const p=await driver.project(stem,{view:'output-proof',outputIntent:intent,page:1,overprint:true,colorant});
        assert.equal(p.engine,'mokrew');
        const image=Buffer.from(p.image,'base64');
        writeFileSync(join(output,stem+'-'+colorant+'.png'),image);
        plates[colorant]=(await sampleOverprint(image)).map(rgba=>rgba[0]);
      }
      assert.deepEqual(plates,{Cyan:[0,0,255,255],Magenta:[255,255,255,255],Yellow:[255,0,enabled?0:255,0],
        Black:[255,255,255,255],EchoMagentaInk:[255,255,0,255]});
      driver.close(stem);
      await driver.release();
      if (compareInks) await renderInkComparison(join(output,stem+'.pdf'),join(output,stem),Object.keys(plates),true);
      report.push({stem,plates,operatorIndex:altered[0][1]});
    }
  }
  writeFileSync(join(output,'S03-008-plates.json'),JSON.stringify(report));
});

test('S03-008 compare all five physical plate differences', {skip: !compareInks}, () => verify('inks', output));

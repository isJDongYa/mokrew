import assert from 'node:assert/strict';
import { execFileSync, spawnSync } from 'node:child_process';
import { mkdirSync,readFileSync,writeFileSync,existsSync } from 'node:fs';
import { join,resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';
import { createCanvas,Image,DOMMatrix,loadImage } from '@napi-rs/canvas';
import { fixture as named,buildPlates } from './pdf-core-ink-fixture.mjs';
import { overprintFixture,buildOverprintFixture,width,height,points } from './pdf-overprint-fixture.mjs';

const fixtures=resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pdf');
const output=resolve(process.argv[3] ?? 'dist/test-results/pdf-overprint');
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const cli=process.env.MOKREW_MUTOOL;

const load=(pkg,file)=>import(pathToFileURL(join(tree,'node_modules/@mokrew',pkg,'dist',file)));
const {create}=await load('growth.document.pdf','format.js');
const {parsePdfDocumentModel}=await load('growth.document.pdf','engine/pdfRuntime/document/pdfDocumentModel.js');
const {decodePdfStreamData}=await load('growth.document.pdf','engine/pdfRuntime/filters/pdfFilters.js');
const ref=objectNumber=>({kind:'ref',objectNumber,generationNumber:0});
const intent='output-intent:9:0';
const blocked=()=>{throw new Error('The PDF engine must not spawn an external proofer')};
const make=()=>create({context:async()=>({createCanvas,Image,DOMMatrix})},{existsSync,readFileSync},{spawn:blocked});

export function assertOverprinted(values) {
  const [cyan,green,red,yellow]=values;
  assert.ok(cyan[0]<45 && cyan[1]>200 && cyan[2]>220,JSON.stringify(values));
  assert.ok(green[0]<45 && green[1]>200 && green[2]<55,JSON.stringify(values));
  assert.ok(red[0]>190 && red[1]<90 && red[2]<55,JSON.stringify(values));
  assert.ok(yellow[0]>210 && yellow[1]>210 && yellow[2]<55,JSON.stringify(values));
}
export async function sampleOverprint(png) {
  const image=await loadImage(png);
  const canvas=createCanvas(image.width,image.height),context=canvas.getContext('2d');
  context.drawImage(image,0,0);
  return Object.values(points).map(([x,y])=>[...context.getImageData(Math.floor(x*image.width/width),Math.floor((height-y)*image.height/height),1,1).data]);
}

test('PDF-K-077 native process and spot inks from the current AST, without spawning a PDF tool',async()=>{
  mkdirSync(output,{recursive:true});
  const path=join(fixtures,overprintFixture);
  const bytes=readFileSync(path);
  const parsed=parsePdfDocumentModel(bytes);
  const sourceIcc=parsed.resolve(ref(8));
  const icc=decodePdfStreamData(sourceIcc.data,sourceIcc.dict);
  assert.deepEqual(bytes,buildOverprintFixture(icc));
  const driver=make();
  const doc=(id,bytes)=>({id,name:overprintFixture,bytes,history:[],cursor:0,cleanCursor:0});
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
  driver.apply('source',{kind:'pdf.appendText',pageNumber:1,x:30,y:164,fontSize:12,text:'Pending native proof'});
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
  assert.deepEqual(icc,decodePdfStreamData(parsePdfDocumentModel(revised).resolve(ref(8)).data,sourceIcc.dict));
  assertOverprinted(await sampleOverprint(reopened));
  writeFileSync(join(output,'pdf-78-mokrew-overprint-reopened.png'),reopened);
  await driver.release();
});

test('PDF-K-077 process, DeviceN, RGB alternate, stroke OPM and None by individual plate and composite',async()=>{
  mkdirSync(output,{recursive:true});
  const driver=make(),bytes=readFileSync(join(fixtures,named));
  assert.deepEqual(bytes,buildPlates(readFileSync(join(fixtures,overprintFixture))));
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
  const src=parsePdfDocumentModel(readFileSync(path)).resolve(ref(8));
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
    const gs=process.env.MOKREW_GS;
    const base=join(output,'gs'+version);
    const args=['-dSAFER','-dBATCH','-dNOPAUSE','-q','-sDEVICE=tiffsep','-r144'];
    if (process.env.MOKREW_GS_WASM) {
      const {default:factory}=await import(pathToFileURL(resolve(process.env.MOKREW_GS_WASM)));
      const mod=await factory({print:()=>{},printErr:line=>console.error(line)});
      mod.FS.writeFile('/source.pdf',readFileSync(file));
      assert.equal(mod.callMain([...args,'-sOutputFile=/proof-%d.tif','/source.pdf']),0);
      for(const suffix of ['', '(Cyan)', '(Magenta)', '(Yellow)', '(Black)', '(EchoMagentaInk)']) {
        const tail='-1'+suffix+'.tif';
        writeFileSync(base+tail,mod.FS.readFile('/proof'+tail));
      }
    } else {
      assert.ok(gs,'Ghostscript is required for the independent plate comparison');
      execFileSync(gs,[...args,'-sOutputFile='+base+'-%d.tif',file]);
    }
    const result=JSON.parse(execFileSync('python3',['-c',`import json,sys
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
  const {parsePdfDocumentAst:parse,compilePdfDocumentAst:compile,applyPdfDocumentAstMutation:apply,
    readPdfAstContentStream:content,replacePdfContentStreamAstNodes:replace}=await load('growth.document.pdf','engine/pdfRuntime/document/pdfDocumentAst.js');
  const {parsePdfContentStreamAst:program}=await load('growth.document.pdf','engine/pdfRuntime/content/pdfContentStream.js');
  const {exercise}=await import('./pdf-standard-session.mjs');
  const {sha}=await import('./pdf-core-runtime.mjs');
  const src=readFileSync(join(fixtures,overprintFixture)),a=parse(src);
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
      {kind:'pdf.appendText',pageNumber:1,x:30,y:164,fontSize:12,text:'Same spot'},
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
      await driver.close?.(stem);
      if (process.env.MOKREW_GS_WASM) {
        const {default:factory}=await import(pathToFileURL(resolve(process.env.MOKREW_GS_WASM)));
        const mod=await factory({print:()=>{},printErr:line=>console.error(line)});
        mod.FS.writeFile('/source.pdf',copy);
        assert.equal(mod.callMain(['-dSAFER','-dBATCH','-dNOPAUSE','-q','-sDEVICE=tiffsep','-r144',
          '-sOutputFile=/proof-%d.tif','/source.pdf']),0);
        for(const plane of Object.keys(plates)){
          writeFileSync(join(output,stem+'-'+plane+'.tif'),mod.FS.readFile('/proof-1('+plane+').tif'));
        }
      }
      report.push({stem,plates,operatorIndex:altered[0][1]});
    }
  }
  writeFileSync(join(output,'S03-008-plates.json'),JSON.stringify(report));
});

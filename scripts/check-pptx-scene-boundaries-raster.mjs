import assert from 'node:assert/strict';
import {mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {createCanvas,loadImage} from '@napi-rs/canvas';
import {unzipSync} from 'fflate';
import {createPptxDocumentSession as open} from '../dist/tree/node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js';
import {renderPage} from '../dist/tree/node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/render/pageRaster.js';
import {files,sha,space,target} from './check-pptx-scene-boundaries.mjs';

const root=resolve(process.argv[2]),native=join(root,'native'),desktop=join(root,'desktop');
const out=join(root,'rasters');
mkdirSync(out,{recursive:true});
const source=join(process.env.MOKREW_TEST1_DIR,'__echoink_document_fixtures__/pptx',files[0]);
const read=path=>JSON.parse(readFileSync(path));
const build=sha(readFileSync('dist/tree/tree-lock.json'));
const written=read(join(native,'groups.json')),measure=read(join(desktop,'files/measurements.json'));
assert.equal(written.build,build);
assert.equal(sha(readFileSync(source)),written.original);
assert.equal(measure.original[0],written.original);
assert.equal(measure.build,readFileSync(join(desktop,'build.sha256'),'utf8').trim());
assert.equal(measure.build,build);
const report={build,desktop:measure.build,runs:[],matched:[]};

// Integrate the covered fraction in the unoccluded white gap between the
// boxes. The cross-group connector is outside this short central strip.
function width(ctx,[a,b],half,margin){
  const length=Math.hypot(a.x-b.x,a.y-b.y);
  const ux=(a.x-b.x)/length,uy=(a.y-b.y)/length;
  const mx=(a.x+b.x)/2,my=(a.y+b.y)/2;
  const r=Math.ceil(Math.hypot(half,margin))+1;
  const ox=Math.floor(mx)-r,oy=Math.floor(my)-r,w=2*r+1;
  const {data}=ctx.getImageData(ox,oy,w,w);
  const ink=[149,70,33],background=[255,255,255];
  const dir=ink.map((c,i)=>background[i]-c),square=dir.reduce((s,v)=>s+v*v,0);
  let area=0,baseline=0,paint=0,total=0;
  for(let i=0;i<w*w;i++){
    const x=i%w+ox+.5-mx,y=Math.floor(i/w)+oy+.5-my;
    const within=Math.abs(x*ux+y*uy)<=half&&Math.abs(x*uy-y*ux)<=margin;
    if(!within)continue;
    const rgb=[data[4*i],data[4*i+1],data[4*i+2]];
    const frac=Math.max(0,Math.min(1,dir.reduce((v,c,j)=>v+c*(background[j]-rgb[j]),0)/square));
    const residual=rgb.map((value,j)=>Math.abs(value-background[j]+dir[j]*frac));
    assert.ok(residual.every(n=>n<=3),'unexpected paint inside strip '+rgb);
    total++;area+=frac;baseline+=Number(frac===0);paint+=Number(frac===1);
  }
  assert.ok(baseline&&paint);
  return {center:{x:mx,y:my},half,margin,total,baseline,paint,coverage:area,width:area/(2*half)};
}
for(const step of [0,1,2,3,4]){
  const file=step?join(native,'scene-3-'+step+'.pptx'):source;
  const bytes=readFileSync(file);
  assert.equal(sha(bytes),step?written.steps[step-1].output:written.original);
  const doc=open(files[0],bytes);
  try{
    const ast=doc.ast(),slide=ast.presentation.slides[2],view=space(slide);
    const {ctx,metadata}=renderPage({ast,entries:doc.entries(),snapshot:sha(bytes)},slide,{width:3840});
    assert.equal(metadata.failureCount,0);
    const factor=metadata.width/metadata.size.width;
    const coords=view.check('73').positions.map(p=>({x:p.x*factor,y:p.y*factor}));
    const line=view.shape('73').line;
    assert.equal(line.width,4);assert.equal(line.color,'#954621');
    const expected=4*12700*factor*([1,2].includes(step)?target.bounds.height/3023000:1);
    const sample=width(ctx,coords,20,19);
    assert.ok(Math.abs(sample.width-expected)<.2,JSON.stringify({step,sample,expected}));
    const image=ctx.canvas.toBuffer('image/png');
    writeFileSync(join(out,'frame-'+step+'.png'),image);
    report.runs.push({step,scale:factor,source:sha(bytes),image:sha(image),coords,expected,sample});
  }finally{doc.close()}
}
const turned=measure.lines.find(item=>item.stage==='turned').internal;
const image=await loadImage(join(desktop,'screens/desktop-scene-turned.png'));
assert.equal(image.width,1660);assert.equal(image.height,1020);
const ctx=createCanvas(image.width,image.height).getContext('2d');
ctx.drawImage(image,0,0);
const screen=width(ctx,turned.ends,8,6);
const nominal=report.runs[1].sample.width/report.runs[1].expected*turned.expectedStroke;
assert.ok(Math.abs(screen.width-nominal)<.2,JSON.stringify({screen,nominal}));
report.screen={sample:screen,fromRaster:nominal,expected:turned.expectedStroke,style:turned.stroke};
// ZIP entry timestamps are not drawing content. Compare the complete file
// list and every decompressed payload, including relationship parts.
for(const [file,reference]of [['detached','scene-3-4'],['vertical','scene-1-1']]){
  const saved=readFileSync(join(desktop,'files',file+'.pptx'));
  assert.equal(sha(saved),measure[file]);
  const title=file==='detached'?files[0]:files[1];
  const parsed=open(title,saved);
  try{assert.equal((await parsed.validateSchema({})).invalidParts,0)}finally{parsed.close()}
  const a=unzipSync(saved),b=unzipSync(readFileSync(join(native,reference+'.pptx')));
  assert.deepEqual(Object.keys(a).sort(),Object.keys(b).sort());
  for(const name in a)assert.deepEqual(a[name],b[name]);
  report.matched.push({file,sha:sha(saved),count:Object.keys(a).length,invalidParts:0});
}
writeFileSync(join(out,'proof.json'),JSON.stringify(report,null,2)+'\n');
console.log('Internal line, CSS pixels',screen.width,'vs',nominal,'from the physical device bitmap');

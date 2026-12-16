// Read-only P047 screenshot audit. Expects before-*, visibility-* and overlap/
// runs made with MOKREW_PPTX_GROUP_PROBE=1. Never redraw the presentation.
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {createCanvas,loadImage} from '@napi-rs/canvas';
import {sha256} from './pptx-external-agent-roundtrip.mjs';

const [root,out]=process.argv.slice(2);
assert(root&&out);
const load=(dir,file)=>JSON.parse(readFileSync(join(root,dir,file),'utf8'));
async function image(dir,frame){
  const png=readFileSync(join(root,dir,'desktop-'+frame.label+'.png'));
  const img=await loadImage(png);
  const ctx=createCanvas(img.width,img.height).getContext('2d');
  ctx.drawImage(img,0,0);
  const {x,y,width,height}=frame.view.rect;
  assert(x>=0&&y>=0&&x+width<=img.width&&y+height<=img.height);
  const data=ctx.getImageData(0,0,img.width,img.height).data;
  const color=(x,y)=>{
    assert(Number.isInteger(x)&&Number.isInteger(y)&&x>=0&&y>=0&&x<img.width&&y<img.height);
    const offset=(y*img.width+x)*4;
    assert.equal(data[offset+3],255);
    return '#'+Buffer.from(data.subarray(offset,offset+3)).toString('hex').toUpperCase();
  };
  const page=ctx.getImageData(Math.floor(x),Math.floor(y),Math.ceil(x+width)-Math.floor(x),Math.ceil(y+height)-Math.floor(y));
  return {png:sha256(png),page:sha256(Buffer.from(page.data)),color,data,width:img.width,height:img.height};
}
const result={visibility:[],probes:[]};
const slides=[['9','2','3','4','5','6','7','8'],['7','2','3','4','5','6'],['7','2','3','4','8','5','6']];
for(const method of ['save','copy']){
  const paths=['before-'+method,'visibility-'+method];
  const [a,b]=paths.map(dir=>load(dir,'result.json'));
  assert.equal(a.tree,b.tree);
  assert.equal(a.source,a.output);assert.equal(b.source,b.output);
  assert.notEqual(a.source,b.source);
  result.tree=a.tree;
  for(const [index,ids] of slides.entries()){
    const n=index+1;
    const [first,last]=[a,b].map(r=>r.receipt.frames[index]);
    const expected=ids.map(i=>'slide:'+i);
    for(const {view} of [first,last]){
      assert.equal(view.page,String(n));
      assert(view.items.every(v=>v.rendered&&v.visibility==='visible'&&v.opacity==='1'&&v.rect.width>0&&v.rect.height>0));
    }
    assert.deepEqual(first.view.items.map(o=>o.key),expected);
    assert.deepEqual(last.view.items.map(o=>o.key),index===2?[...expected.slice(0,-2),'slide:6','slide:5']:expected);
    assert.deepEqual(first.view.rect,last.view.rect);
    const [prior,next]=await Promise.all([image(paths[0],first),image(paths[1],last)]);
    assert.equal(prior.page,next.page,'cropped actual slide must be identical outside the overlap diagnostic');
    assert.equal(prior.width,next.width);assert.equal(prior.height,next.height);
    let differences=0;const extent=[prior.width,prior.height,0,0];
    for(let i=0;i<prior.data.length;i+=4){
      if(prior.data[i]===next.data[i]&&prior.data[i+1]===next.data[i+1]&&prior.data[i+2]===next.data[i+2]&&prior.data[i+3]===next.data[i+3])continue;
      const x=i/4%prior.width,y=Math.floor(i/4/prior.width);
      differences++;extent[0]=Math.min(extent[0],x);extent[1]=Math.min(extent[1],y);
      extent[2]=Math.max(extent[2],x);extent[3]=Math.max(extent[3],y);
    }
    let region;
    if(index===2){
      // Match the Agent's region selector in slide coordinates, then check
      // a surrounding pixel patch in each independently captured frame.
      const rect=first.view.rect,point={x:2600000,y:1200000};
      const x=Math.round(rect.x+point.x*rect.width/12192000);
      const y=Math.round(rect.y+point.y*rect.height/6858000);
      for(const picture of [prior,next])for(let v=-4;v<=4;v++)for(let u=-4;u<=4;u++){
        assert.equal(picture.color(x+u,y+v),'#DCEFEB');
      }
      region={point,x,y,samplesPerImage:81,expected:'#DCEFEB'};
    }
    result.visibility.push({method,page:n,input:a.source,output:b.source,before:first.view,after:last.view,region,
      files:[prior.png,next.png],pageRgba:prior.page,nonPagePixels:differences,extent:differences?extent:null});
  }
}
const folder='overlap/step-b',control='overlap/outer';
const b=load(folder,'result.json'),other=load(control,'result.json');
assert.equal(b.tree,result.tree);assert.equal(other.tree,result.tree);
const composition=load('overlap','diagnostic.json');
assert.equal(composition.steps[1].output,b.source);
const moving=load('overlap/control','diagnostic.json');
assert.equal(moving.source,b.output);assert.equal(moving.steps[0].output,other.source);
const {slideSize,rotation,bounds,childBounds,children}=composition.steps[1].after;
assert.deepEqual(bounds,childBounds);assert.equal(rotation,27);
const [green,gold]=children;
assert.equal(green.id,'5');assert.equal(gold.id,'6');
const x0=Math.max(green.bounds.x,gold.bounds.x),y0=Math.max(green.bounds.y,gold.bounds.y);
const width=Math.min(...children.map(c=>c.bounds.x+c.bounds.width))-x0;
const height=Math.min(...children.map(c=>c.bounds.y+c.bounds.height))-y0;
assert(width>0&&height>0);
const test={x:x0+width/2,y:y0+height/4};
const center={x:bounds.x+bounds.width/2,y:bounds.y+bounds.height/2};
const angle=rotation*Math.PI/180,c=Math.cos(angle),s=Math.sin(angle);
const point={x:center.x+(test.x-center.x)*c-(test.y-center.y)*s,y:center.y+(test.x-center.x)*s+(test.y-center.y)*c};
result.overlap={x0,y0,width,height,center,test,point};
const frames=b.receipt.frames;
assert.deepEqual(frames.map(f=>f.label.split('-').at(-1)),['before','live','undo','redo','reopened']);
for(const [i,f] of frames.entries()){
  const present=i===0||i===2?gold:green;
  const {rect,items}=f.view;
  assert.equal(items.at(-1).key,'slide:'+present.id);
  const im=await image(folder,f);
  const x=Math.round(rect.x+rect.width*point.x/slideSize.width);
  const y=Math.round(rect.y+rect.height*point.y/slideSize.height);
  let samples=0;
  for(let v=-4;v<=4;v++)for(let u=-4;u<=4;u++){
    assert.equal(im.color(x+u,y+v),present.fill);
    samples++;
  }
  result.probes.push({label:f.label,png:im.png,x,y,top:present.id,color:present.fill,samples});
}
const original=frames.at(-1),raised=other.receipt.frames.at(-1);
const pane=original.view.rect;
assert.deepEqual(pane,raised.view.rect);
const title=original.view.items.find(o=>o.key==='slide:2');
assert.deepEqual(title,raised.view.items.at(-1));
assert.equal(title.text,'Contiguous object group');
const lower=await image(folder,original),upper=await image(control,raised);
let changed=0,text=0;
for(let y=Math.floor(pane.y);y<Math.ceil(pane.y+pane.height);y++)for(let x=Math.floor(pane.x);x<Math.ceil(pane.x+pane.width);x++){
  const index=(y*lower.width+x)*4;
  if([0,1,2,3].every(k=>lower.data[index+k]===upper.data[index+k]))continue;
  const box=title.rect;
  assert(x>=box.x&&x<box.x+box.width&&y>=box.y&&y<box.y+box.height);
  if(lower.color(x,y)===green.fill&&upper.color(x,y)==='#18354B')text++;
  changed++;
}
assert(text>0&&changed>=text);
result.title={lower:lower.png,upper:upper.png,box:title.rect,changed,solidGreenToInk:text};
writeFileSync(resolve(out),JSON.stringify(result,null,2)+'\n',{flag:'wx'});
console.log('P047 paired pages',result.visibility.length,'probes',result.probes.map(r=>r.color),'title',result.title);

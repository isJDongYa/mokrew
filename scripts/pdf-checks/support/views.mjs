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
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import { canvas } from './raster.mjs';
const { loadImage,createCanvas } = canvas;
import {out,sample,sha} from './runtime.mjs';
import {fixture} from './commands.mjs';

const stamp=({revision,cursor,dirty})=>({revision,cursor,dirty});
const ready=async(ctx,file,check,load=sample)=>{
  const name=typeof file==='string'&&file.endsWith('.pdf')?file:fixture(file);
  const bytes=load(name);
  let {id,path}=await ctx.open(name,bytes);
  const call=(method,params)=>ctx.send('document.'+method,{id,...params});
  const q=(scope,params)=>ctx.query(id,scope,params);
  const view=async (view,args)=>(await call('preview',{revision:(await status()).revision,view,...args})).content;
  const status=()=>call('status');
  const apply=async edit=>call('pdfEdit',{revision:(await status()).revision,edit});
  const source=sha(bytes);
  const saveAs=async label=>{
    assert.equal(sha(readFileSync(path)),source);
    await call('save',{revision:(await status()).revision});
    await call('discard');
    const bytes=readFileSync(path);
    writeFileSync(join(out,label+'.pdf'),bytes);
    id=(await ctx.send('document.open',{path,editor:true})).id;
    assert.equal((await status()).dirty,false);
    await call('mode',{edit:true});
    return sha(bytes);
  };
  const restored=async(check,after)=>{
    const edit=await status();
    await call('command',{direction:'undo'});
    assert.equal((await status()).cursor,edit.cursor-1);
    await check();
    await call('command',{direction:'redo'});
    assert.equal((await status()).cursor,edit.cursor);
    await after();
  };
  const common={call,path,q,view,status,apply,restored,saveAs,name,source};
  try {await check(common)} finally {await call('discard')}
};
const png=(name,image)=>{
  const data=Buffer.from(image,'base64');
  assert.equal(data.subarray(0,8).toString('hex'),'89504e470d0a1a0a');
  writeFileSync(join(out,name+'.png'),data);
  return sha(data);
};
async function pixels(raw) {
  const picture=await loadImage(Buffer.from(raw,'base64'));
  const ctx=createCanvas(picture.width,picture.height).getContext('2d');
  ctx.drawImage(picture,0,0);
  return ctx.getImageData(0,0,picture.width,picture.height);
}

export {stamp,ready,png,pixels};

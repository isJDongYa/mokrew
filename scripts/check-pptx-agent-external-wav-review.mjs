// Offline P101 and P123, using both SHA-locked inputs and External saves.
// Arguments: fixture directory, external135 directory, handoff-controls-external.json,
// optional new result JSON and External 30324 result root. No GUI or playback engine required.
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';

import { waveInputs } from './pptx-external-wave-inputs.mjs';
const [fixtures, external, manifest, target, newer] = process.argv.slice(2);
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const load = name => import(pathToFileURL(join(tree,
  'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime',name+'.js')));
const { createPptxDocumentSession:open } = await load('session');
const { pptxMediaDuration } = await load('ast/mediaDuration');
const { staticMediaReview } = await load('ast/agentPageReview');
const hash = bytes => createHash('sha256').update(bytes).digest('hex');
const inputs = waveInputs(fixtures,external,manifest,newer);
const report = {build:readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim(),
  controls:hash(readFileSync(manifest)), readings:[]};

test('Only known audio aliases affect static review. Links remain unavailable.', () => {
  const media = {type:'audio',mimeType:'audio/x-wav',resourceId:'clip'};
  for (const mimeType of ['audio/not-real','audio/x-wav-unknown','audio/x-ms-wma']) {
    assert.equal(staticMediaReview({...media,mimeType}).playbackCheck,'unsupported-container');
  }
  assert.equal(staticMediaReview({...media,type:'video'}).playbackCheck,'unsupported-container');
  for (const externalSource of [undefined,'https://example.invalid/clip.wav']) {
    const check = staticMediaReview({...media,resourceId:undefined,externalSource});
    assert.equal(check.playbackCheck,'unavailable');
    assert.equal(check.source,externalSource ? 'external' : 'missing');
  }
});

for (const {key,expected,path,side,sha} of inputs) {
  test(key+' '+side+' | Agent page and shape review agree on unchanged embedded WAV', () => {
    const bytes = readFileSync(path);
    assert.equal(hash(bytes),sha);
    const doc = open(path,bytes);
    try {
      const ast = doc.ast(), state = doc.state();
      const page = doc.preview({view:'pptx-agent-page',selector:{page:1,width:320}}).metadata.review;
      const [audio] = page.objects.filter(item=>item.shapeId==='91' && item.media);
      assert.equal(audio.selector.scope,'shape');
      assert.equal(audio.selector.slideId,'256');
      const read = selector => doc.preview({view:'pptx-agent-ast',selector}).pptx.shape;
      const shape = read(audio.selector);
      assert.equal(shape.type,'audio');
      const media = shape.media;
      assert.equal(media.source,'embedded');
      assert.equal(media.mimeType,side==='source'?'audio/wav':'audio/x-wav');
      assert.equal(media.playback.volume,expected.volume);
      assert.equal(media.narration,key==='P123');
      if (key==='P123') {
        assert.equal(media.playback.autoplay,true);
        assert.equal(media.playback.startDelayMs,330);
        assert.deepEqual(media.trim,{startMs:620,endMs:370});
      }
      // Check the bytes behind the exact active AST binding, not its extension.
      const clip = doc.readPreviewResource(media.resourceId);
      const wav = Buffer.from(clip.bytes);
      assert.equal(clip.mimeType,media.mimeType);
      assert.equal(wav.length,expected.bytes);
      assert.equal(hash(wav),expected.sha);
      assert.equal(wav.toString('ascii',0,4),'RIFF');
      assert.equal(wav.toString('ascii',8,12),'WAVE');
      const duration = pptxMediaDuration(wav);
      assert.equal(duration,expected.duration);
      assert.equal(pptxMediaDuration(wav.subarray(0,12)),undefined);
      const video = read({scope:'shape',slideId:'256',shapeId:'90',detail:true}).media;
      assert.equal(video.captions.total,side==='source'?1:0);
      assert.equal(video.playback.muted,true);
      assert.equal(video.playback.volume,48);
      const insert = {kind:'presentation.addAudio',slideId:'256',shapeId:'12345',name:'cue.wav',
        dataBase64:wav.toString('base64'),bounds:{x:2000,y:2000,width:600000,height:600000}};
      assert.throws(()=>doc.preflight({...insert,mimeType:'audio/x-wav'}), /MIME type is unsupported: audio\/x-wav/);
      assert.equal(doc.preflight({...insert,mimeType:'audio/wav'}).changed,true);
      assert.strictEqual(doc.ast(),ast);
      assert.deepEqual(doc.state(),state);
      assert.equal(hash(readFileSync(path)),hash(bytes));
      for (const field of ['mimeType','resourceId','sourceRelationshipId','playbackCheck','preview']) {
        assert.equal(audio.media[field],media[field],field);
      }
      assert.equal(media.preview,'static-only');
      report.readings.push({key,side,package:hash(bytes),mime:media.mimeType,resourceId:media.resourceId,
        audio:hash(wav),size:wav.length,duration,playback:media.playback,trim:media.trim,
        playbackCheck:media.playbackCheck,pageCheck:audio.media.playbackCheck,
        captionCount:video.captions.total,aliasInsertionRejected:true});
      assert.equal(media.playbackCheck,'not-tested');
    } finally {
      doc.close();
    }
  });
}

test('All selected files inspected', () => {
  assert.equal(report.readings.length,inputs.length);
  if (target) writeFileSync(target,JSON.stringify(report,null,2)+'\n',{flag:'wx'});
});


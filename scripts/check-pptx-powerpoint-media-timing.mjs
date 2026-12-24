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
import { tree } from './document-check.mjs';
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';

const [fixtureRoot, outputDirectory] = process.argv.slice(2).map(path => resolve(path));
assert.ok(fixtureRoot && outputDirectory, 'Provide the test1 PPTX fixture directory and output directory.');
mkdirSync(outputDirectory, { recursive:true });
const load = path => import(pathToFileURL(join(tree, 'node_modules/@mokrew', path)).href);
const { createPptxDocumentSession } = await load('growth.document.pptx/dist/engine/pptxRuntime/session.js');
const { parseOoxmlXml } = await load('document/dist/opc/ooxml/xmlAst.js');
const codecTool = process.env.MOKREW_FFMPEG ?? 'ffmpeg';
const probeTool = process.env.MOKREW_FFPROBE ?? 'ffprobe';
const decoded = new TextDecoder();
const sha256 = bytes => createHash('sha256').update(bytes).digest('hex');
const archiveRead = name => readFileSync(join(fixtureRoot, name));
const title = 'Click Intake gate to reveal Process check';
const sourceMedia = 'pptx-55-audio-video-captions.pptx';
const sourceTiming = 'pptx-58-native-animation-cues-and-paragraphs.pptx';
const sourceFilm = 'pptx-55-replacement-local.webm';
const sourcePoster = 'pptx-80-background-inspection.png';
const videoFilename = 'replacement-h264.mp4';
const movie = join(outputDirectory, videoFilename);
const track = archiveRead('pptx-55-harbor-english.vtt');

const children = node => node?.children?.filter(child => child.kind === 'element') ?? [];
const child = (node, name) => children(node).find(item => item.name.localName === name);
const descendants = node => children(node).flatMap(item => [item, ...descendants(item)]);
const attr = (node, name) => node?.attributes?.find(value => value.name.localName === name)?.value;
const partXml = (session, path) => parseOoxmlXml(decoded.decode(session.entries().get(path)), path);
const slide = session => session.ast().presentation.slides[0];
const apply = (session, kind, settings) => {
  const result = session.apply({ kind:`presentation.${kind}`, slideId:slide(session).id, ...settings });
  assert.equal(result.changed, true, kind);
};

async function roundtrip(id, source, filename, edit, check) {
  const path = join(fixtureRoot, source);
  const original = archiveRead(source);
  const session = createPptxDocumentSession(path, original);
  try {
    await edit(session);
    const edited = session.serialize();
    assert.notDeepEqual(edited, original);
    const saved = join(outputDirectory, filename);
    writeFileSync(saved, edited);
    const reopened = createPptxDocumentSession(saved, readFileSync(saved));
    try {
      const schema = await reopened.validateSchema({});
      assert.equal(schema.invalidParts, 0);
      const proof = await check(reopened, session);
      return { id, source:path, sourceSha256:sha256(original), saved, savedSha256:sha256(edited), schemaChecked:schema.checkedParts,
        status:'native-ast-save-reopen-verified', ...proof };
    } finally { reopened.close(); }
  } finally { session.close(); }
}

// Use the same source clip with the recommended PowerPoint Mac codec/container profile.
execFileSync(codecTool, ['-v','error','-nostdin','-y','-i',join(fixtureRoot,sourceFilm),
  '-c:v','libx264','-pix_fmt','yuv420p','-c:a','aac','-movflags','+faststart',movie]);
const codecs = JSON.parse(execFileSync(probeTool, ['-v','error','-show_entries','stream=codec_name',
  '-of','json',movie])).streams.map(stream => stream.codec_name);
assert.deepEqual(codecs, ['h264']);
const poster = archiveRead(sourcePoster);
const media = readFileSync(movie);

const mediaProof = await roundtrip('PPTX-V015', sourceMedia, 'V015-h264-color-card-poster.pptx', session => {
  const shapeId = '90';
  const old = slide(session).elements.find(item => item.id === shapeId);
  assert.equal(old.posterResourceId, 'ppt/media/inspection-original.png');
  assert.notDeepEqual(Buffer.from(session.readPreviewResource(old.posterResourceId).bytes), poster);
  assert.notDeepEqual(Buffer.from(session.readPreviewResource(old.resourceId).bytes), media);
  apply(session, 'replaceVideo', { shapeId,name:videoFilename,mimeType:'video/mp4',dataBase64:media.toString('base64') });
  apply(session, 'setMediaPoster', { shapeId,poster:{ name:sourcePoster,mimeType:'image/png',dataBase64:poster.toString('base64') } });
  apply(session, 'addMediaCaption', { shapeId,label:'Harbor English',language:'en-US',dataBase64:track.toString('base64') });
}, reopened => {
  const first = slide(reopened);
  const video = first.elements.find(item => item.id === '90');
  assert.equal(video.name, 'Inspection walk-through');
  assert.equal(video.type, 'video');
  assert.equal(video.mimeType,'video/mp4');
  assert.equal(video.relationshipId,'rIdFixtureVideo');
  assert.deepEqual(Buffer.from(reopened.readPreviewResource(video.resourceId).bytes), media);
  assert.deepEqual(Buffer.from(reopened.readPreviewResource(video.posterResourceId).bytes), poster);
  assert.deepEqual(video.mediaCaptions.map(item => item.language), ['zh-CN','en-US']);
  assert.deepEqual(Buffer.from(reopened.readPreviewResource(video.mediaCaptions[1].resourceId).bytes), track);
  const nodes = descendants(partXml(reopened, first.partPath));
  const picture = nodes.find(node => node.name.localName === 'pic' && descendants(node).some(x => x.name.localName === 'cNvPr' && attr(x,'id') === '90'));
  assert.ok(picture);
  assert.equal(attr(descendants(picture).find(node => node.name.localName === 'videoFile'),'link'),'rIdFixtureVideo');
  assert.equal(attr(descendants(picture).find(node => node.name.localName === 'media'),'embed'),'rIdFixtureVideoExt');
  const rel = partXml(reopened, first.partPath.replace('/slides/','/slides/_rels/') + '.rels');
  const byId = id => descendants(rel).find(node => attr(node,'Id') === id);
  const link = attr(byId('rIdFixtureVideo'),'Target');
  assert.equal(attr(byId('rIdFixtureVideoExt'),'Target'),link);
  assert.equal(attr(byId('rIdFixtureVideo'),'TargetMode'),undefined);
  const blip = descendants(picture).find(node => node.name.localName === 'blip');
  assert.ok(attr(byId(attr(blip,'embed')),'Target').endsWith('/' + video.posterResourceId.split('/').at(-1)));
  return { slide:1, video:video.name, bounds:video.bounds, posterPart:video.posterResourceId, posterSha256:sha256(poster),
    mediaPart:video.resourceId, mediaSha256:sha256(media), codecs };
});

const timingProof = await roundtrip('PPTX-V016', sourceTiming, 'V016-intake-gate-trigger.pptx', session => {
  for (const item of slide(session).animations) apply(session, 'removeAnimation', { animationId:item.id });
  apply(session, 'setShapeText', { shapeId:'2',paragraphs:[{ runs:[{ text:title }] }] });
  apply(session, 'addAnimation', { shapeId:'5',preset:'fade',trigger:'shapeClick',triggerShapeId:'4',durationMs:420,delayMs:250 });
}, (reopened, edited) => {
  const first = slide(reopened);
  assert.equal(first.animations.length,1);
  assert.deepEqual(first.animations,slide(edited).animations);
  const [effect] = first.animations;
  assert.deepEqual([effect.trigger,effect.triggerShapeId,effect.targetShapeId,effect.delayMs,effect.durationMs],
    ['shapeClick','4','5',250,420]);
  const xml = partXml(reopened, first.partPath);
  const nodes = descendants(xml);
  const seq = nodes.find(node => node.name.localName === 'seq' && attr(child(node,'cTn'),'nodeType') === 'interactiveSeq');
  assert.ok(seq);
  const gate = child(seq,'cTn');
  assert.equal(attr(gate,'evtFilter'),'cancelBubble');
  const condition = child(child(gate,'stCondLst'),'cond');
  assert.deepEqual([attr(condition,'evt'),attr(condition,'delay'),attr(child(child(condition,'tgtEl'),'spTgt'),'spid')],['onClick','0','4']);
  const next = child(child(seq,'nextCondLst'),'cond');
  assert.deepEqual([attr(next,'evt'),attr(next,'delay'),attr(child(child(next,'tgtEl'),'spTgt'),'spid')],['onClick','0','4']);
  const end = child(gate,'endSync');
  assert.deepEqual([attr(end,'evt'),attr(end,'delay'),attr(child(end,'rtn'),'val')],['end','0','all']);
  const group = time => child(child(child(time,'childTnLst'),'par'),'cTn');
  const outer = group(gate), inner = group(outer);
  for (const timed of [outer,inner]) {
    assert.equal(attr(timed,'fill'),'hold');
    assert.equal(attr(child(child(timed,'stCondLst'),'cond'),'delay'),'0');
  }
  const node = group(inner);
  assert.equal(attr(node,'id'),effect.id);
  assert.equal(attr(child(child(node,'stCondLst'),'cond'),'delay'),'250');
  const behaviors = child(node,'childTnLst');
  assert.deepEqual(children(behaviors).map(item=>item.name.localName),['set','animEffect']);
  const reveal = child(behaviors,'set');
  const primer = child(reveal,'cBhvr');
  assert.equal(attr(child(primer,'cTn'),'dur'),'1');
  assert.equal(attr(child(child(primer,'tgtEl'),'spTgt'),'spid'),'5');
  assert.equal(child(child(primer,'attrNameLst'),'attrName').children[0].value,'style.visibility');
  assert.equal(attr(child(child(reveal,'to'),'strVal'),'val'),'visible');
  const behavior = child(behaviors,'animEffect');
  assert.equal(attr(behavior,'transition'),'in');
  assert.equal(attr(child(child(child(behavior,'cBhvr'),'tgtEl'),'spTgt'),'spid'),'5');
  assert.equal(attr(child(child(behavior,'cBhvr'),'cTn'),'id'),effect.behaviorTimeNodeId);
  const shape = id => first.elements.find(item => item.id === id);
  return { slide:1, titles:{ instructions:title,trigger:shape('4').text,target:shape('5').text },
    bounds:{ trigger:shape('4').bounds,target:shape('5').bounds }, delayMs:effect.delayMs,durationMs:effect.durationMs };
});

const treeLock = readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim();
writeFileSync(join(outputDirectory,'media-timing-native.json'),JSON.stringify({ treeLock, results:[mediaProof,timingProof] },null,2) + '\n');
console.log(`Verified native edit, schema and save/reopen for ${mediaProof.id} and ${timingProof.id}.`);

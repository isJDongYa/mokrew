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
// Added attribute defaults in 29500:2026, verified against the raw XML,
// active typed AST, inspector, Agent projection and the native scheduler.
import assert from 'node:assert/strict';
import { writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { installed } from '../document-check.mjs';
import { sha256 as sha } from '../pptx-external-agent-roundtrip.mjs';
import { decks, session as runtime } from './support/deck.mjs';
import { applyWithHistory, archiveModes, validateParts, writeCopy } from './support/native-edits.mjs';

const { read: sample, output, build } = decks('timing-defaults');
const { createPptxDocumentSession: open } = await runtime();
const { readArchiveText, writeArchiveText, readOoxmlArchive, writeOoxmlArchive } = await installed('document/dist/opc/opc/package.js');
const { childOoxmlElements, findOoxmlElements, getOoxmlAttribute, parseOoxmlXml, serializeOoxmlXml,
  ooxmlElement, ooxmlName, setOoxmlAttribute } = await installed('document/dist/opc/ooxml/xmlAst.js');
const { pptxSlideSchedule } = await installed('pptx-shared/dist/pptx-timeline.js');

const cases = [
  ['P095','pptx-48-timing-contexts-and-transition-gallery.pptx','ppt/slides/slide5.xml'],
  ['P233','regressions/xsd-strict-timing/pptx-v004-strict-animation-timeline-and-transitions.pptx','ppt/slides/slide1.xml'],
];
const controls = {
  cTn:{presetSubtype:['0','3'],dur:['0','690'],restart:['always','never'],display:['true','false'],
    afterEffect:['false','true'],nodePh:['false','true']},
  cond:{delay:['0','230']},
  cBhvr:{additive:['base','repl'], accumulate:['none','always'],xfrmType:['pt','img'],override:['normal','childStyle']},
  anim:{calcmode:['lin','discrete'],valueType:['num','str']},
  animClr:{clrSpc:['rgb','hsl']},
  animMotion:{origin:['parent','layout'],path:['','M 0 0 L 0.25 0.25 E'],pathEditMode:['relative','fixed'],rAng:['0','90000']},
  animScale:{zoomContents:['false','true']},
  cmd:{type:['call','evt']},
};
const attr = (node,key) => getOoxmlAttribute(node,'',key);
function hosts(xml, fixture = false) {
  const root = childOoxmlElements(xml)[0];
  const ns = root.name.namespaceUri;
  const all = (parent,name) => findOoxmlElements(parent,ns,name);
  const cTn = all(root,'cTn').find(e => attr(e,'id') === '19');
  const local = name => ooxmlName(root.name.prefix,name,ns);
  if (fixture && !childOoxmlElements(cTn,ns,'stCondLst').length) {
    cTn.children.unshift(ooxmlElement(local('stCondLst'),[],[ooxmlElement(local('cond'))]));
  }
  const cond = all(childOoxmlElements(cTn,ns,'stCondLst')[0],'cond')[0];
  const result = {cTn,cond};
  for (const key of Object.keys(controls)) result[key] ??= all(root,key)[0];
  return result;
}
function variant(original,part,mode) {
  const data = readOoxmlArchive(original);
  const xml = parseOoxmlXml(readArchiveText(data,part),part);
  const selected = hosts(xml,true);
  for (const [key,fields] of Object.entries(controls)) {
    for (const [name,values] of Object.entries(fields)) setOoxmlAttribute(selected[key],ooxmlName('',name,''),values[mode]);
  }
  writeArchiveText(data,part,serializeOoxmlXml(xml));
  return writeOoxmlArchive(data);
}
function inspect(session,part,mode) {
  const page = session.ast().presentation.slides.find(p => p.partPath === part);
  const rows = [];
  for (let offset = 0; ; ) {
    const result = session.preview({view:'presentation-timing-structure',slideId:page.id,offset});
    rows.push(...result.rows);
    offset += result.pageSize;
    if (offset >= result.total) break;
  }
  const projected = [];
  let offset = 0, snapshot;
  do {
    const response = session.preview({view:'pptx-agent-ast',selector:{scope:'timing',slideId:page.id,detail:true,offset,limit:100,snapshot}});
    snapshot ??= response.snapshot;
    projected.push(...response.pptx.nodes.items);
    offset = response.pptx.nodes.nextOffset;
  } while (offset !== undefined);
  assert.deepEqual(projected,rows);
  const time = rows.find(row => row.name.localName === 'cTn' && attr(row,'id') === '19');
  const observed = {};
  for (const [key,fields] of Object.entries(controls)) {
    const target = key === 'cTn' ? time : rows.find(row => row.name.localName === key &&
      (key !== 'cond' || row.path.startsWith(time.path + '/')));
    assert.ok(target?.effectiveAttributes,key);
    for (const [name,values] of Object.entries(fields)) {
      const authored = attr(target,name);
      assert.equal(authored,values[mode],key + '.' + name);
      const expected = {value:values[mode] ?? values[0],source:mode < 0 ? 'iso-2026-default' : 'explicit'};
      assert.deepEqual(target.effectiveAttributes[name],expected);
      observed[key + '.' + name] = {...expected,path:target.path,type:target.kind};
    }
  }
  const animation = page.animations.find(a => a.id === '19');
  assert.equal(animation.durationMs,mode === 1 ? 690 : 0);
  assert.equal(animation.delayMs,mode === 1 ? 230 : 0);
  assert.equal(animation.restart,mode === 1 ? 'never' : 'always');
  assert.equal(animation.presetSubtype,mode === 1 ? 3 : 0);
  const timeline = pptxSlideSchedule(page);
  const effect = timeline.find(s => s.animationId === '19');
  assert.equal(effect.delay,animation.delayMs);
  assert.equal(effect.duration,animation.durationMs);
  assert.equal(effect.end - effect.start,Math.max(1,animation.durationMs));
  return {observed,animation,timeline};
}

for (const [source,name,part] of cases) {
  test('IS-04 IS-05 ' + source,async () => {
    const original = sample(name);
    const records = [];
    for (const [mode,key] of [[-1,'absent'],[0,'explicit'],[1,'alternate']]) {
      const input = variant(original,part,mode);
      const doc = open(name,input);
      const label = source + '-' + key;
      try {
        const initial = inspect(doc,part,mode);
        const record = {key,initial,sha256:sha(input),writes:[]};
        const page = doc.ast().presentation.slides.find(s => s.partPath === part);
        const other = doc.ast().presentation.slides.find(s => s.partPath !== part);
        const commands = [
          {kind:'presentation.setSlideHidden',slideId:other.id,hidden:!other.hidden},
          {kind:'presentation.updateAnimation',slideId:page.id,animationId:'17',delayMs:357},
        ];
        for (const [n,command] of commands.entries()) {
          applyWithHistory(doc,command);
          const changed = inspect(doc,part,mode);
          assert.deepEqual(changed.observed,initial.observed);
          for (const archiveMode of archiveModes) {
            const file = label + '-' + n + '-' + archiveMode + '.pptx';
            const path = join(output,file);
            const saved = writeCopy(doc,path,archiveMode,n?undefined:other.partPath);
            const xml = readArchiveText(readOoxmlArchive(saved),part);
            if (!n) assert.equal(xml,readArchiveText(readOoxmlArchive(input),part));
            const physical = hosts(parseOoxmlXml(xml,part));
            for (const [key,fields] of Object.entries(controls)) {
              for (const [field,values] of Object.entries(fields)) assert.equal(attr(physical[key],field),values[mode]);
            }
            const cold = open(path,saved);
            try {
              assert.deepEqual(inspect(cold,part,mode),changed);
              if (n) assert.equal(cold.ast().presentation.slides.find(s => s.id === page.id).animations.find(a => a.id === '17').delayMs,357);
              const validation = await validateParts(cold,part);
              record.writes.push({file,sha256:sha(saved),archiveMode,command,validation});
            } finally { cold.close() }
          }
        }
        records.push(record);
      } finally { doc.close() }
    }
    assert.deepEqual(records[0].initial.animation,records[1].initial.animation);
    assert.deepEqual(records[0].initial.timeline,records[1].initial.timeline);
    assert.notDeepEqual(records[0].initial.timeline,records[2].initial.timeline);
    writeFileSync(join(output,source + '-defaults.json'),JSON.stringify({build,source,name,part,sourceSha256:sha(original),records})+'\n');
  });
}

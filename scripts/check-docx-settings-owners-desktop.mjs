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
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {strFromU8,unzipSync} from 'fflate';
import {gallery,settingParts,settings,web,library,online,options,guid} from './docx-setting-fixtures.mjs';
import {setup} from './check-docx-status-reading-desktop.mjs';
export const sample=[gallery];

export async function checkSettingOwners(c){
  const t=await setup(c,gallery,'definition-owners',(xml,parts)=>{
    settingParts(parts);return xml;
  });
  const input=unzipSync(readFileSync(join(c.project,gallery)));
  const summary=w=>({
    track:w.trackChanges,source:w.settings.flags.trackChanges,flags:w.settings.flags,view:w.settings.view,
    proof:w.settings.proofState,revision:w.settings.revisionView,template:w.settings.template,legacy:w.settings.legacyCompatibility,
    breaking:w.settings.lineBreaking,version:w.settings.compatibilityMode,
    browser:w.webSettings.browserTarget,encoding:w.webSettings.encoding,settings:w.glossaryDefinitions.settings,
    libraryEncoding:w.glossaryDefinitions.webSettings.encoding,
    entries:w.glossary.map(g=>({id:g.id,name:g.name,guid:g.guid,category:g.category,behaviors:g.behaviors,
      order:g.blocks.map(b=>b.listMarker?.text)})),
  });
  const first=await t.focus();await t.place(first,3);
  const before=summary(t.word);
  assert.equal(before.track,false);
  assert.equal(before.settings.flags.trackChanges,true);
  assert.deepEqual(before.view,{mode:'outline',zoomType:'fullPage',zoomPercent:125});
  assert.equal(before.settings.view.zoomPercent,93);
  assert.deepEqual([before.encoding,before.libraryEncoding],['UTF-8','GB18030']);
  assert.equal(before.entries[2].guid,guid);
  assert.deepEqual(before.entries[2].order,['G8.']);
  await t.to('review');await t.shot('before');
  const current=summary(await t.step('track in main',()=>t.press('修订','review'),summary));
  assert.deepEqual(current,{...before,track:true,source:true,flags:{...before.flags,trackChanges:true}});
  await t.shot('tracking');
  const {zip}=await t.cold('tracked',summary);
  for(const part of [library,web,options,online,'word/_rels/settings.xml.rels','word/glossary/_rels/options.xml.rels'])
    assert.deepEqual(zip[part],input[part],part);
  const xml=strFromU8(zip[settings]);
  assert.match(xml,/<x:zoom w:percent="666"\/>/u);
  assert.match(xml,/<x:trackRevisions\/>/u);
  assert.match(xml,/x:percent="3"/u);
  c.passed('DOCX-definition-owners');
}

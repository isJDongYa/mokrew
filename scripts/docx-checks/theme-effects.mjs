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
import {unzipSync,strFromU8} from 'fflate';
import {select,clean} from '../docx-session-command.mjs';
import {themedCopy} from '../docx-theme-preset-input.mjs';

const theme='word/theme/theme1.xml';
const part=bytes=>strFromU8(unzipSync(bytes)[theme]);
const shape=d=>clean(Object.fromEntries(['drawingId','width','height','strokeWidth','stroke','fill','outerShadow','themeEffectIndex'].map(key=>[key,d[key]])));
const drawing=w=>w.blocks.filter(n=>n.type==='drawing').map(shape);
for(const [key,name,width,depth] of [['minimal','Minimal',6350,null],['soft','Soft',12700,19050],['raised','Raised',19050,38100]]){
  select('theme-effects','D114',key,()=>{
    const command={kind:'word.setDocumentTheme',effects:key};
    return {command,archive:true,parts:[theme],invalid:[{...command,effects:'other'},{...command,effects:0},{...command,drawingOptions:[]}],
      async read({w,ui,query,overview}){
        assert.deepEqual(overview.themePalette.formats,clean(w.themePalette.formats));
        assert.deepEqual(drawing(w),drawing(ui));
        const figures=await query('drawings',{limit:10});
        const details=await Promise.all(figures.items.map(async({id})=>shape((await query('drawings',{id})).item)));assert.deepEqual(details,drawing(w));
        return {shapes:drawing(w),theme:overview.themePalette};
      },
      verify(a,b){
        const old=a.value.shapes,[linked,fixed]=b.value.shapes;
        assert.deepEqual(old[1],fixed);assert.equal(linked.strokeWidth,width);
        assert.equal(linked.outerShadow?.distance??null,depth);
        assert.equal(b.value.theme.formats.name,name);
        assert.deepEqual(a.value.theme.palette,b.value.theme.palette);assert.equal(a.value.theme.fontName,b.value.theme.fontName);
        assert.deepEqual(a.w.blocks.map(n=>n.text),b.w.blocks.map(n=>n.text));
        assert.equal(old[0].width,linked.width);assert.equal(old[0].height,linked.height);
        return {name,linked,fixed};
      },
      inspect(bytes){
        const xml=part(bytes);
        assert.match(xml,/<a:glow rad="9400">/u);
        assert.equal((xml.match(/<a:outerShdw /gu)??[]).length,depth?3:0);
        return {glow:true,shadows:depth?3:0};
      },
    };
  },themedCopy);
}

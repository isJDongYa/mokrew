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
import {witness} from './support/standard-sources.mjs';
// Build local and inherited variants on actual page and form trees. Retain
// all widget references, content streams and names outside the edited branch.
import assert from 'node:assert/strict';
import {join} from 'node:path';
import {readFileSync, writeFileSync, mkdirSync} from 'node:fs';
import {compile, out, sha} from './support/runtime.mjs';
import {strict, entries, ref, obj, patch, dict, apply} from './support/standard-session.mjs';

const db={};
const dir=join(out,'fixtures');
mkdirSync(dir,{recursive:true});
function write(file,a,objects,descriptors){
    const before=witness(file);
    const result=compile(apply(a,{objects}));
    const reopened=strict(result);
    assert.equal(reopened.pageTreeRepairs.length,0);
    const digest=sha(result);
    assert.notEqual(digest,sha(before));
    const name='ancestor-'+file+'-'+digest.slice(0,14)+'.pdf';
    writeFileSync(join(dir,name),result);
    assert.deepEqual(readFileSync(join(dir,name)),result);
    db[digest]={file:name,source:file,base:sha(before),descriptors};
}
{
    const file='F074',a=strict(witness(file));
    const root=entries(a,8);
    const objects=[patch(a,8,{Kids:root.Kids.map((_,i)=>ref(40+i))})];
    const descriptors=[];
    for(const [i,kind] of ['BtnCheckbox','BtnRadio','Choice','Tx','Sig','BtnPush'].entries()){
        const leaf=9+i,parent=40+i,sibling=50+i;
        const old=entries(a,leaf);
        const local={FT:old.FT,Ff:old.Ff??0,DA:old.DA??'/Body 12 Tf 0 g'};
        for(const key of ['V','DV','Opt','TI'])if(old[key]!==undefined)local[key]=old[key];
        if(kind==='Tx')local.MaxLen=12;
        if(kind==='Choice')local.I=[3];
        const inherited={...local,DA:'/Body 10 Tf 0 g',Ff:local.Ff|4};
        if(kind==='Tx')Object.assign(inherited,{MaxLen:14,DV:'BACKUP',V:'SIBLING'});
        if(kind==='Choice')Object.assign(inherited,{TI:1,DV:'WB'});
        objects.push(obj(parent,dict({...inherited,T:'Branch'+i,Parent:ref(8),Kids:[ref(leaf),ref(sibling)]})),
            patch(a,leaf,{...local,Parent:ref(parent)}),
            obj(sibling,dict({Parent:ref(parent),T:'Control',DA:'/Body 8 Tf 0 g',Ff:local.Ff})));
        descriptors.push({schema:'Field'+kind,leaf,parent,sibling,acroform:32});
    }
    write(file,a,objects,descriptors);
}
{
    const file='F232',a=strict(witness(file));
    const media=entries(a,21).MediaBox;
    const objects=[patch(a,21,{CropBox:[6,6,352,234],Rotate:180}),
        patch(a,7,{MediaBox:[0,0,355,239]}),
        patch(a,11,{MediaBox:[0,0,350,239],CropBox:[14,12,330,216]}),
        patch(a,9,{MediaBox:media,Resources:ref(6),Rotate:0,CropBox:media})];
    write(file,a,objects,[
        {schema:'PageObject',leaf:11,parent:7,sibling:19,page:11},
        {schema:'PageTreeNode',leaf:7,parent:21,sibling:9,page:19}]);
}
writeFileSync(join(out,'ancestors.json'),JSON.stringify(db,null,2));

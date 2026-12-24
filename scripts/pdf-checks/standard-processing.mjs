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
import {after} from 'node:test';
import {verify} from './support/standard-verify.mjs';
import {installed} from '../document-check.mjs';
import assert from 'node:assert/strict';
import {out, read, engine} from './support/runtime.mjs';
import {obj, ref, dict, name, apply} from './support/standard-session.mjs';
import {tree, source, props, variants, replace} from './support/standard-variants.mjs';

const {readPdfAstField:field}=await engine('document/pdfAstFields');
const {writePdfWithFullCrossReference:fresh}=await installed('document/dist/pdf/document/pdfIncrementalUpdate.js');
const {describePdfFlashParameters:flash}=await engine('document/pdfRichMediaLegacy');
const {extractPdfMetadata:meta}=await engine('document/pdfMetadataStructure');
const step=(group,type,ink)=>dict({GTS_ProcStepsGroup:name(group),...(type?{GTS_ProcStepsType:name(type)}:{}),
    ...(ink?{GTS_ProcStepsColorant:name(ink)}:{})});
const stepCheck=n=>({owner:ref(n),kind:'step'});
for(const n of ['18-095','18-096','18-097','18-098','21-278']){
    const owner=n==='21-278'?8:10;
    const get=a=>read(a,{scope:'layers'}).items.find(x=>x.id==='ocg:'+owner+':0').processingStep;
    const {base,run,finish}=variants(n,'F031',[owner],{printChecks:[stepCheck(owner)]},get);
    const set=v=>replace(base,owner,['GTS_Metadata'],v);
    const member=(k,v)=>replace(base,owner,['GTS_Metadata','GTS_ProcSteps'+k],v);
    if(n==='18-095'||n==='18-096'){
        assert.equal(get(base).colorant,'Magenta');
        const ink=v=>member('Colorant',v);
        run('cyan',[ink(name('Cyan'))],null,(_,s)=>assert.equal(s.colorant,'Cyan'));
        run('default',[ink(name('Default'))]);
        run('ordinary-cut',[set(step('Structural','Cutting'))],null,(_,s)=>assert.equal(s.colorant,undefined));
        run('optional',[set(step('White'))]);
        run('missing',[ink(undefined)],'pdf-print.missing-required');
        for(const k of ['None','All'])run(k,[ink(name(k))],'pdf-print.reserved');
        run('type',[ink('Cyan')],'pdf-print.type');
        const plural=step('PlateMaking','Cutting');
        plural.entries.GTS_ProcStepsColorants=name('Magenta');
        run('legacy-spelling',[set(plural)],'pdf-print.missing-required');
        run('duplicate-spelling',[set(dict({...plural.entries,GTS_ProcStepsColorant:name('Black')}))],'pdf-print.unknown-key');
    }else if(n==='18-097'){
        for(const group of ['White','Primer','Varnish','Legend','Dimensions','Braille'])
            run(group,[set(step(group))],null,(_,s)=>assert.equal(s.group,group));
        run('structural',[set(step('Structural','Folding'))]);
        run('positions',[set(step('Positions','Barcode'))]);
        run('omit',[member('Group',undefined)],'pdf-print.missing-required');
        run('wrong',[member('Group','Structural')],'pdf-print.type');
        run('unknown',[member('Group',name('Camera'))],'pdf-print.name');
    }else if(n==='18-098'){
        for(const type of ['Cutting','Bleed','NoMark']){
            run('plate-'+type,[set(step('PlateMaking',type,'Black'))],null,(_,s)=>assert.equal(s.type,type));
            run('need-ink-'+type,[set(step('PlateMaking',type))],'pdf-print.missing-required');
        }
        for(const group of ['Structural','Positions','PlateMaking'])
            run('need-type-'+group,[set(step(group))],'pdf-print.missing-required');
        run('optional',[set(step('White'))]);
        run('wrong',[member('Type','Bleed')],'pdf-print.type');
        run('wrong-group',[set(step('Structural','Barcode'))],'pdf-print.group');
        run('wrong-plate',[set(step('PlateMaking','Folding','Black'))],'pdf-print.group');
        run('other',[set(step('Positions','Hologram'))]);
    }else{
        run('omit',[set(undefined)],null,(_,s)=>assert.equal(s,undefined));
        run('separate',[set(ref(14)),obj(14,step('Structural','Creasing'))],null,(_,s)=>assert.equal(s.type,'Creasing'));
        run('wrong',[set('Structural')],'pdf-print.type');
        run('other-metadata',[set(dict({XXNote:'Proof'}))],null,(_,s)=>assert.equal(s,undefined));
    }
    finish();
}
{
    const input=tree(source('F031'));
    const nodes=[...input.model.objects.values()].map(o=>obj(ref(o.objectNumber,o.generationNumber),o.value));
    const at=v=>fresh(nodes,{Root:ref(1)},v);
    const options={printChecks:[stepCheck(10)]};
    assert.equal(tree(at('1.7'),options).model.header.version,'1.7');
    assert.throws(()=>tree(at('1.6'),options),{code:'pdf-print.version'});
    const {base,run,finish}=variants('18-097-version',at('1.6'),[1,10],{},a=>read(a,{scope:'layers'}).items[3].processingStep);
    run('enabled',[replace(base,1,['Version'],name('1.7'))],null,(_,s)=>assert.deepEqual(s.issues,[]));
    finish();
}
for(const id of ['20-497','20-498']){
    const rule={owner:ref(12),path:['BindingMaterialName'],required:false,requiredWhen:{key:'Binding',equals:'Material'},
        minVersion:2,extension:{prefix:'ADBE',baseVersion:'1.7',levels:[3,5,8]},preserveFrom:2,
        alternatives:[{type:'string-text'}]};
    const options={strictFields:true,fieldRules:[rule]};
    const inspect=a=>({field:field(a,rule),material:flash(a.model,ref(12)).material});
    const {base,run,finish}=variants(id,'F186',[1,12],options,a=>inspect(a).material);
    assert.equal(inspect(base).material,'Steel');
    const set=v=>replace(base,12,['BindingMaterialName'],v);
    run('changed',[set('Quartz')],null,(_,s)=>assert.equal(s,'Quartz'));
    run('name',[set(name('Quartz'))],'pdf-field.type');
    run('omit',[set(undefined)],'pdf-field.missing-required');
    const {BindingMaterialName,...rest}=props(base,12);
    run('none',[obj(12,dict({...rest,Binding:name('None')}))]);
    run('incorrect-key',[obj(12,dict({...rest,BindingMaterial:'Steel'}))],'pdf-field.missing-required');
    run('no-declaration',[replace(base,1,['Extensions'],undefined)],'pdf-field.version');
    run('lower-level',[replace(base,1,['Extensions','ADBE','ExtensionLevel'],2)],'pdf-field.version');
    const old=run('preserve',[replace(base,1,['Version'],name('2.0'))],null,a=>{
        assert.equal(field(a,rule).preservationOnly,true);
        assert.throws(()=>apply(a,{objects:[set('Copper')]}),{code:'pdf-field.preservation-only'});
    });
    assert.equal(old.detail,'Steel');
    finish();
}
{
    const rule={owner:ref(16),path:['GTS_PDFXVersion'],required:false,
        extension:{profile:'PDF/X',baseVersion:'1.0'},alternatives:[{type:'string-text'}]};
    const claims=a=>meta(a.model).declarations.filter(d=>d.family==='PDF/X');
    const {base,run,finish}=variants('21-113','F196',[1,16],{fieldRules:[rule],strictFields:true},claims);
    const set=v=>replace(base,16,['GTS_PDFXVersion'],v);
    run('omit',[set(undefined)],null,(_,r)=>assert.equal(r[0].source,'xmp'));
    run('sibling',[replace(base,16,['Title'],'Plate review')]);
    run('type',[set(name('PDF/X-4'))],'pdf-field.type');
    const remove=replace(base,1,['Metadata'],undefined);
    run('info-only',[remove],null,(_,r)=>assert.equal(r[0].source,'document-info'));
    run('no-profile',[set('Other'),remove],'pdf-field.version');
    run('ordinary',[set(undefined),remove],null,(_,r)=>assert.deepEqual(r,[]));
    finish();
}

after(() => verify('variants', out));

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

const tags=async(_,ctx)=>({tree:(await ctx.view()).logicalStructure});
const elem=(s,id)=>s.tree.elements.find(e=>e.id==='struct:'+id+':0');
const word='Revised pier inventory';
const group=async(query,ctx)=>({layers:(await query('layers')).items,config:(await ctx.view()).optionalContent});
const visible=(groupId,value)=>({operation:'setOptionalContentGroupVisibility',groupId,visible:value});
const lock=(groupId,value)=>({operation:'setOptionalContentGroupLocked',groupId,locked:value});
const red='ocg:4:0',green='ocg:5:0',plate='ocg:9:0';
const visibleIds=state=>state.layers.filter(g=>g.visible).map(g=>g.id);
const phase={file:12,capture:group};

export const cases=[
  {id:'KM4-001',file:46,capture:tags,edit:{operation:'setStructureElement',elementId:'struct:24:0',role:'Formula'},
    reject:()=>[[{operation:'setStructureElement',elementId:'struct:24:0',role:'not-mapped'},/not defined/]],
    verify(a,b) {
      assert.equal(elem(a,24).effectiveRole.role,'Formula');
      assert.equal(elem(a,24).type,'Formula');
      assert.deepEqual(a.tree.roleMap,b.tree.roleMap);
      assert.deepEqual(a.tree.parentTree,b.tree.parentTree);
      assert.deepEqual(a.pages,b.pages);
    }},
  {id:'KM4-002',file:61,capture:tags,edit:{operation:'setStructureOrder',parentId:'struct:15:0',
    order:['struct:17:0','struct:16:0','struct:18:0','struct:19:0']},
    verify(a,b) {
      const [left,right,...others]=elem(b,15).kids;
      assert.deepEqual(elem(a,15).kids,[right,left,...others]);
      assert.deepEqual(a.tree.parentTree,b.tree.parentTree);
      // Only reading order changes. Compare content operators and operands.
      assert.deepEqual(a.pages.map(p=>p.operations),b.pages.map(p=>p.operations));
    }},
  {id:'KM4-003',file:51,capture:tags,edit:{operation:'setStructureTableHeaders',elementId:'struct:17:0',headerIds:['struct:15:0']},
    reject:()=>[[{operation:'setStructureTableHeaders',elementId:'struct:17:0',headerIds:['struct:16:0']},/header cells/]],
    verify(a,b){
      const header=elem(a,15);
      assert.equal(header.type,'TH');
      assert.ok(header.structureId);
      assert.deepEqual(elem(a,17).attributes[0].values,{ColSpan:1,Headers:[header.structureId]});
      assert.equal(a.tree.idTree.entries.find(e=>e.key===header.structureId).elementRef,header.ref);
      assert.deepEqual(elem(a,14),elem(b,14));
      assert.deepEqual(a.pages,b.pages);
    }},
  {id:'KM4-004',file:46,capture:tags,
    prepare:({apply})=>apply({operation:'appendText',pageNumber:1,x:30,y:28,fontSize:10,text:word}),
    async edit(_,ctx){
      const item=(await ctx.query('text',{page:1})).items.find(r=>r.text===word);
      return {operation:'tagContent',role:'P',pageNumber:1,target:item.editTarget};
    },
    verify(a,b) {
      const added=a.tree.elements.filter(e=>!b.tree.elements.some(f=>e.ref===f.ref));
      assert.equal(added.length,1);
      assert.equal(added[0].type,'P');
      const [kid]=added[0].kids;
      assert.equal(kid.kind,'mcid');
      assert.equal(kid.pageRef,'3:0');
      assert.equal(a.tree.parentTree.entries.find(e=>e.key===0).elementRefs[kid.mcid],added[0].ref);
      assert.deepEqual(a.pages[0].words,b.pages[0].words);
      assert.deepEqual(a.pages.slice(1),b.pages.slice(1));
    }},
  {id:'KM4-005',file:45,capture:async(_,ctx)=>({parts:(await ctx.view()).documentParts}),
    edit:{operation:'setDocumentPartRanges',ranges:[{id:'dpart:10:0',start:1,end:2},{id:'dpart:11:0',start:3,end:3}]},
    verify(a,b){
      assert.deepEqual(a.parts.issues,[]);
      assert.deepEqual(a.parts.pageLinks.map(p=>[p.partRef,p.verified]),[['10:0',true],['10:0',true],['11:0',true]]);
      assert.deepEqual(a.parts.nodes.map(n=>n.pageCoverage.count),[3,2,1]);
      assert.deepEqual(a.parts.nodes.map(n=>n.metadata),b.parts.nodes.map(n=>n.metadata));
      assert.deepEqual(a.pages,b.pages);
    }},
  {id:'KM4-006',file:'alternate',capture:group,
    edit:b=>({operation:'applyOptionalContentConfiguration',configId:b.config.alternateConfigs[1].id}),
    verify(a,b){
      // Applying an alternate copies its state, not its metadata.
      assert.equal(a.config.defaultConfig.name,b.config.defaultConfig.name);
      assert.deepEqual(a.config.alternateConfigs,b.config.alternateConfigs);
      const source=b.config.alternateConfigs[1];
      for(const key of ['on','off','baseState'])assert.deepEqual(a.config.defaultConfig[key],source[key]);
      assert.deepEqual(a.config.defaultConfig.on,[]);
      assert.deepEqual(a.config.defaultConfig.off,[]);
      assert.deepEqual(visibleIds(b),['ocg:8:0']);
      assert.deepEqual(visibleIds(a),['ocg:7:0','ocg:8:0']);
    }},
  {id:'KM4-007',file:97,capture:group,prepare:({apply})=>apply(visible(plate,false)),
    edit:{operation:'setOptionalContentBaseState',baseState:'OFF'},
    verify(a,b){
      assert.equal(a.config.defaultConfig.baseState,'OFF');
      assert.deepEqual(a.config.defaultConfig.off,[plate]);
      assert.deepEqual(visibleIds(a),[]);
      assert.deepEqual(a.layers,b.layers);
    }},
  {id:'KM4-008',...phase,edit:lock(green,true),
    reject:()=>[[{operation:'batch',edits:[lock(green,true),visible(green,true)]},/locked/]],
    verify(a,b) {
      assert.equal(a.layers[1].locked,true);
      assert.deepEqual(visibleIds(a),visibleIds(b));
      assert.deepEqual(a.layers[0],b.layers[0]);
    },
    followup:()=>visible(red,false),verifyFollowup(a){
      assert.deepEqual(visibleIds(a),[]);
      assert.equal(a.layers[1].locked,true);
    }},
  {id:'KM4-009',...phase,edit:visible(green,true),
    verify(a,b) {
      assert.deepEqual(visibleIds(b),[red]);
      assert.deepEqual(visibleIds(a),[green]);
      assert.deepEqual(a.layers[1].exclusiveWith,[red]);
      assert.deepEqual(a.config.defaultConfig.radioButtonGroups,b.config.defaultConfig.radioButtonGroups);
    }},
  {id:'KM4-009-plate',file:97,capture:group,edit:visible(plate,false),
    reject:()=>[[{operation:'applyOptionalContentConfiguration',configId:'occonfig:index:0'},/not found/],
      [{operation:'batch',edits:[lock(plate,true),visible(plate,false)]},/locked/]],
    verify(a,b) {
      assert.deepEqual(visibleIds(b),[plate]);
      assert.deepEqual(visibleIds(a),[]);
      assert.deepEqual(a.config.defaultConfig.usageApplications,b.config.defaultConfig.usageApplications);
    }},
];

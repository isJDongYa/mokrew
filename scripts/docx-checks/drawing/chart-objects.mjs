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

const ids=(...keys)=>keys.map(k=>'GA-'+String(k).padStart(3,'0'));
const drawings=[
 ['sp','Sp','<cdr:spPr/>'],
 ['cxnSp','CxnSp','<cdr:spPr/>'],
 ['pic','Pic','<cdr:blipFill/><cdr:spPr/>'],
 ['graphicFrame','GraphicFrame','<cdr:xfrm/><a:graphic><a:graphicData uri="urn:empty"/></a:graphic>'],
 ['grpSp','GrpSp','<cdr:grpSpPr/>'],
];
function element([kind,name,body],number=45,extra='',content=''){
 return '<cdr:'+kind+extra+'><cdr:nv'+name+'Pr><cdr:cNvPr id="'+number+'" name="Figure '+number+'"/><cdr:cNv'+name+'Pr/></cdr:nv'+name+'Pr>'+body+content+'</cdr:'+kind+'>';
}
export function chartObjects({svg,point,second,layer}){
 const cases=[];
 const from=point('from',0,0),to=point('to',1,1);
 const relative=object=>'<cdr:relSizeAnchor>'+from+to+object+'</cdr:relSizeAnchor>';
 const absolute=object=>'<cdr:absSizeAnchor>'+point('from',1,1)+'<cdr:ext cx="0" cy="27273042316900"/>'+object+'</cdr:absSizeAnchor>';
 function invalid(name,codes,content) {
   cases.push({name:'object-'+name,ids:codes,scene:svg(content),invalid:layer,issue:'chart-drawing-structure',reject:true});
 }
 for(const [index,spec] of drawings.entries()){
   const [kind,part]=spec,nonVisual=2*index+1,model=nonVisual+1;
   for(const [anchor,make] of [[14,relative],[15,absolute]]){
     for(const custom of [false,true]){
       const group=kind==='grpSp';
       const settings=custom&&!group?' fPublished="true" macro="Tag"'+(kind==='sp'?' fLocksText="0" textlink="A1"':''):'';
       const nested=custom&&group?drawings.map((x,i)=>element(x,50+i)).join(''):'';
       const target=element(spec,45,settings,nested);
       const name='object-'+kind+'-'+anchor+'-'+(custom?'custom':'defaults');
       const scene=svg(make(target)+second);
       const operation={userShape:{id:'45',expectedName:'Figure 45',name:'Survey'}};
       cases.push({name,scene,ids:ids(nonVisual,model,11,12,13,anchor,16,17),operation,
         next:scene.replace('Figure 45','Survey'),inspect(data,changed){
           assert.equal(data.count,2);
           const [a,b]=data.members;
           assert.equal(a.kind,kind);assert.equal(a.id,'45');assert.equal(b.name,'Datum');
           assert.equal(a.name,changed?'Survey':'Figure 45');
           assert.deepEqual(a.from,anchor===14?{x:0,y:0}:{x:1,y:1});
           if(anchor===14)assert.deepEqual(a.to,{x:1,y:1});
           else assert.deepEqual(a.extentEmu,{width:0,height:27273042316900});
           if(group)assert.equal(a.childCount,custom?5:0);
           else {
             assert.equal(a.published,custom);
             assert.equal(a.macro,custom?'Tag':kind==='pic'?'':undefined);
             if(kind==='sp'){assert.equal(a.locksText,!custom);assert.equal(a.textLink,custom?'A1':undefined)}
           }
         }});
     }
   }
   const valid=element(spec);
   invalid(kind+'-missing-properties',ids(nonVisual,model),relative(valid.replace('<cdr:cNv'+part+'Pr/>','')));
   invalid(kind+'-missing-identity',ids(nonVisual),relative(valid.replace('<cdr:cNvPr id="45" name="Figure 45"/>','')));
   invalid(kind+'-missing-content',ids(model),relative(valid.replace(spec[2],'')));
   if(kind==='grpSp')invalid('bad-child',ids(model,11),relative(element(spec,45,'','<cdr:sp/>')));
   else invalid(kind+'-flag',ids(model),relative(element(spec,45,' fPublished="yes"')));
   invalid(kind+'-misplaced',ids(nonVisual,11),relative(valid.replaceAll('cdr:nv','a:nv')));
 }
 const valid=element(drawings[0]),example=relative(valid);
 for(const [name,scene] of [
    ['low',example.replace('>0</cdr:x>','>-0.1</cdr:x>')],['high',example.replace('>1</cdr:y>','>1.0001</cdr:y>')],
    ['missing',example.replace('<cdr:x>0</cdr:x>','')],['order',example.replace('cdr:x>0</cdr:x','cdr:y>0</cdr:y')],
 ])invalid('marker-'+name,ids(12,13,14),scene);
 invalid('unknown-anchor',ids(16,17),example.replaceAll('relSizeAnchor','anchor'));
 invalid('double-member',ids(11,14,16,17),relative(valid+valid));
 invalid('abs-from',ids(13,15,16),absolute(valid).replace(point('from',1,1),''));
 invalid('abs-negative',ids(15),absolute(valid).replace('cx="0"','cx="-1"'));
 invalid('abs-over',ids(15),absolute(valid).replace('cy="27273042316900"','cy="27273042316901"'));
 return cases;
}

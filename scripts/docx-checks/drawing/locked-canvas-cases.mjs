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
import {tag,attr,code} from './drawing-text-cases.mjs';
const root='lockedCanvas',group=root+'.grpSp[0]',shape=root+'.sp[2]',item=shape+'.nvSpPr[0].cNvPr[0]';
const pic=root+'.pic[0]',connector=root+'.cxnSp[0]',frame=root+'.graphicFrame[0]';
const check=(key,expected,extra={})=>({key,expected,...extra});
const initial=(key,value)=>check(key,value,{defaulted:true});
const flags=['noGrp','noSelect','noRot','noChangeAspect','noMove','noResize','noEditPoints','noAdjustHandles',
  'noChangeArrowheads','noChangeShapeType'];
const ext=tag('extLst','',tag('ext',' uri="urn:local:metadata"','<r:mark xmlns:r="urn:local:opaque" code="007"/>'));
const ident=(id,name='Native drawing',attributes='',children='')=>tag('cNvPr',attr('id',id)+attr('name',name)+attributes,children);
const point=tag('off',' x="100" y="100"')+tag('ext',' cx="400" cy="300"');
const xfrm=tag('xfrm','',point);
const props=tag('spPr','',xfrm+tag('prstGeom',' prst="ellipse"'));
const style=tag('style','',tag('lnRef',' idx="1"')+tag('fillRef',' idx="1"')+tag('effectRef',' idx="1"')+tag('fontRef',' idx="major"'));
const inner=tag('txBody','',tag('bodyPr')+tag('p','',tag('r','',tag('t','','Box East'))));
const text=(geo=tag('useSpRect'))=>tag('txSp','',inner+geo+ext);
const start=tag('stCxn',' id="101" idx="0"'),end=tag('endCxn',' id="105" idx="1"');
const fill=tag('blipFill','',tag('blip',' r:embed="rObservation"'));
const types=[
  ['sp','nvSpPr','cNvSpPr','spLocks',shape,82,88,114,115,props,'spPr'],
  ['cxnSp','nvCxnSpPr','cNvCxnSpPr','cxnSpLocks',connector,81,89,116,117,props,'spPr'],
  ['pic','nvPicPr','cNvPicPr','picLocks',pic,83,90,118,119,fill+props,'blipFill'],
  ['grpSp','nvGrpSpPr','cNvGrpSpPr','grpSpLocks',root+'.grpSp[1]',84,91,122,123,tag('grpSpPr','',xfrm),'grpSpPr'],
];
export function canvasCases({xml}){
  const cases=[];
  const locked=xml.match(/<lc:lockedCanvas>.*?<\/lc:lockedCanvas>/su)[0];
  const uri=xml.match(/xmlns:a="([^"]+)"/u)[1],tableURI=uri.replace(/main$/u,'table');
  const full=body=>xml.replace('</lc:lockedCanvas>',()=>body+'</lc:lockedCanvas>');
  const make=(ids,name,xml,reads,error,audio=false)=>cases.push({ids:ids.map(i=>typeof i==='number'?code(i):i),name,xml,reads,error,audio});
  const good=(ids,name,node,reads,audio=false)=>make(ids,name,full(node),reads,undefined,audio);
  const bad=(ids,name,node,error,audio=false)=>make(ids,name,full(node),undefined,error,audio);
  const wrong=(ids,name,search,value,error)=>make(ids,name,xml.replace(search,()=>value),undefined,error);
  const table=tag('tbl','',tag('tblGrid','',tag('gridCol',' w="3000"'))+tag('tr',' h="1200"',tag('tc','',inner)));
  const data=(node,kind=tableURI)=>tag('graphicData',attr('uri',kind),node);
  const graphic=tag('graphic','',data(table));
  const frameNV=tag('nvGraphicFramePr','',ident('110')+tag('cNvGraphicFramePr'));
  const embeddedFrame=(body=graphic)=>tag('graphicFrame','',frameNV+body+xfrm);
  const sc=x=>tag('sp','',tag('nvSpPr','',x+tag('cNvSpPr'))+props);
  const ordinary=ident('200');
  const gd=group+'.grpSpPr[0].xfrm[0]';
  const base=[66,79,87,88,90,91,95,96,114,115,118,119,122,123,248,'LC-001'];
  make(base,'original',xml,[
    check(root,'lockedCanvas'),check(root+'.nvGrpSpPr[0].cNvPr[0]@id','100'),
    check(group+'.nvGrpSpPr[0].cNvPr[0]@id','102'),check(gd+'@rot','5400000',{unit:'degree/60000'}),
    check(gd+'@flipH','1'),initial(gd+'@flipV','false'),
    check(gd+'.chOff[0]@x','10',{unit:'emu'}),check(gd+'.chExt[0]@cy','100',{unit:'emu'}),
    check(group+'.sp[0].spPr[0].prstGeom[0]@prst','ellipse'),
    check(group+'.pic[0].blipFill[0].blip[0]@r:embed','rObservation'),
    initial(group+'.pic[0].nvPicPr[0].cNvPicPr[0]@preferRelativeResize','true'),
    initial(root+'.sp[0].nvSpPr[0].cNvSpPr[0]@txBox','false'),
  ]);
  const groupTransform=root+'.grpSpPr[0].xfrm[0]';
  make([66],'group-defaults',xml,['rot','flipH','flipV'].map(k=>initial(groupTransform+'@'+k,k==='rot'?'0':'false')));
  const properties=tag('grpSpPr',' bwMode="auto"',xfrm+tag('solidFill','',tag('srgbClr',' val="BB3399"'))+
    tag('effectLst')+tag('scene3d','',tag('camera',' prst="perspectiveFront"')+tag('lightRig',' rig="soft" dir="tl"'))+ext);
  const gpr=root+'.grpSp[1].grpSpPr[0]';
  good([123,248],'group-full',tag('grpSp','',tag('nvGrpSpPr','',ordinary+tag('cNvGrpSpPr'))+properties+ext),
    [check(gpr+'@bwMode','auto'),check(gpr+'.solidFill[0].srgbClr[0]@val','BB3399'),check(gpr+'.extLst[0].ext[0]@uri','urn:local:metadata')]);
  wrong([66],'group-transform-order','<a:off x="2040000"','<a:chExt cx="1" cy="1"/><a:off x="2040000"','off');
  wrong([66],'group-bad-flip','flipH="1"','flipH="bad"','xfrm');
  wrong([248],'group-double-fill','</a:grpSpPr>','<a:noFill/><a:grpFill/></a:grpSpPr>','grpFill');
  bad([123,'LC-001'],'group-unexpected',tag('txBody'),'txBody');
  bad(['LC-001'],'canvas-wrong-host',locked,'lockedCanvas');
  wrong(['LC-001'],'canvas-bad-namespace',locked,'<a:lockedCanvas/>','lockedCanvas');
  // 2026 changes a:graphicData's wildcard from strict to lax.
  cases.at(-1).relaxed=true;
  wrong([95,96],'graphic-no-data',/<a:graphic>.*?<\/a:graphic>/su,tag('graphic'),'graphic');
  wrong([95,96],'graphic-extra-data','</a:graphic>',data(table)+'</a:graphic>','graphicData');
  bad([96],'graphic-wrong-place',graphic,'graphic');
  wrong([96],'graphic-bad-ns',/<a:graphic>.*?<\/a:graphic>/su,'<e:graphic xmlns:e="urn:unrelated"/>','graphic');
  for(const value of ['0','4294967295'])good([79,87],'drawing-id-'+value,sc(ident(value)),[check(item+'@id',value)]);
  for(const value of ['-1','4294967296','1.5'])bad([79,87],'drawing-id-'+value,sc(ident(value)),'cNvPr');
  bad([87],'drawing-no-id',sc(ident(undefined)),'cNvPr');
  bad([87],'drawing-no-name',sc(tag('cNvPr',' id="201"')),'cNvPr');
  good([87],'drawing-defaults',sc(ordinary),[initial(item+'@hidden','false'),initial(item+'@descr',''),initial(item+'@title','')]);
  const snd=tag('snd',' r:embed="rSound"');
  const click=tag('hlinkClick',' r:id="rNote"',snd+ext),hover=tag('hlinkHover',' r:id="rNote" tooltip="Weather"',tag('snd',' r:embed="rSound" name="Harbor"'));
  const link=item+'.hlinkClick[0]',over=item+'.hlinkHover[0]';
  good([77,78,87],'drawing-sound',sc(ident('250','Sound',' title="Survey" hidden="true" descr="Read"',click+hover+ext)),[
    check(item+'@hidden','true'),check(item+'@title','Survey'),check(item+'@descr','Read'),
    check(link+'@r:id','rNote'),check(link+'.snd[0]@r:embed','rSound'),initial(link+'.snd[0]@name',''),
    check(over+'@tooltip','Weather'),check(over+'.snd[0]@name','Harbor'),
    ...['invalidUrl','action','tgtFrame','tooltip','history','highlightClick','endSnd'].map(k=>
      initial(link+'@'+k,k==='history'?'true':['highlightClick','endSnd'].includes(k)?'false':'')),
  ],true);
  bad([77,78],'drawing-no-audio-id',sc(ident('250','Cue','',tag('hlinkClick','',tag('snd')))),'snd');
  bad([78],'drawing-sound-repeat',sc(ident('250','Cue','',tag('hlinkClick','',snd+snd))),'snd',true);
  bad([78,87],'drawing-hover-first',sc(ident('250','Cue','',hover+click)),'hlinkClick',true);
  bad([78],'drawing-link-invalid',sc(ident('250','Cue','',tag('hlinkClick',' history="bad"'))),'hlinkClick');
  const defs=[...types,['graphicFrame','nvGraphicFramePr','cNvGraphicFramePr','graphicFrameLocks',frame,85,92,120,121,graphic+xfrm,'graphic']];
  for(const [node,nv,slot,lock,baseKey,lockId,slotId,nvId,hostId,rest,first] of defs){
    const core=baseKey+'.'+nv+'[0]',non=core+'.'+slot+'[0]',lockKey=non+'.'+lock+'[0]';
    const firstId=node==='grpSp'?'411':'401';
    const visual=(body=tag(slot),visualId=ident(firstId))=>tag(nv,'',visualId+body);
    const element=(attrs='',children='',more='',keys='')=>tag(node,'',visual(tag(slot,keys,tag(lock,attrs,children)+more))+rest);
    const switches=lockId===84?['noGrp','noUngrp','noSelect','noRot','noChangeAspect','noMove','noResize']:
      lockId===85?['noGrp','noDrilldown','noSelect','noChangeAspect','noMove','noResize']:
      lockId===83?[...flags,'noCrop']:lockId===82?[...flags,'noTextEdit']:flags;
    const ids=[...([81,82,83].includes(lockId)?[80]:[]),lockId,slotId,nvId,hostId];
    good(ids,'lock-'+lock+'-default',element(),switches.map(key=>initial(lockKey+'@'+key,'false')));
    for(const key of switches){
      good(ids,'lock-'+lock+'-'+key,element(attr(key,'true'),ext,ext),[check(lockKey+'@'+key,'true'),
        check(lockKey+'.extLst[0].ext[0]@uri','urn:local:metadata'),check(non+'.extLst[0].ext[0]@uri','urn:local:metadata')]);
      bad(ids,'lock-'+lock+'-bad-'+key,element(attr(key,'maybe')),lock);
    }
    bad([lockId],'lock-'+lock+'-double-ext',element('',ext+ext),'extLst');
    bad([slotId],'slot-'+node+'-repeat',element('','',tag(lock)),lock);
    bad([nvId],node+'-no-id',tag(node,'',visual(undefined,'')+rest),slot);
    bad([nvId],node+'-no-child',tag(node,'',visual('')+rest),nv);
    bad([hostId],node+'-no-nv',tag(node,'',rest),first);
    bad([hostId],node+'-no-geometry',tag(node,'',visual()),node);
    if(node==='pic'||node==='sp'){
      const name=node==='pic'?'preferRelativeResize':'txBox',value=node==='pic'?'false':'true';
      good([slotId],node+'-label',element('','','',attr(name,value)),[check(non+'@'+name,value)]);
      bad([slotId],node+'-bad-label',element('','','',attr(name,'bad')),slot);
    }
    if(['pic','sp','cxnSp'].includes(node)){
      good([hostId],node+'-style',tag(node,'',visual()+rest+(node==='sp'?text():'')+style+ext),
        [check(baseKey+'.style[0].fontRef[0]@idx','major'),check(baseKey+'.extLst[0].ext[0]@uri','urn:local:metadata')]);
      bad([hostId],node+'-inverted',tag(node,'',visual()+style+rest),'style');
    }
  }
  const endpoints=connector+'.nvCxnSpPr[0].cNvCxnSpPr[0]';
  const linked=content=>tag('cxnSp','',tag('nvCxnSpPr','',ordinary+tag('cNvCxnSpPr','',content))+props);
  good([89,117,212],'connector-ids',linked(start+end),[check(endpoints+'.stCxn[0]@id','101'),check(endpoints+'.stCxn[0]@idx','0'),
    check(endpoints+'.endCxn[0]@id','105'),check(endpoints+'.endCxn[0]@idx','1')]);
  for(const [key,attrs]of [['id',' idx="0"'],['idx',' id="101"']]){
    bad([89,212],'connector-no-'+key,linked(tag('stCxn',attrs)),'stCxn');
  }
  bad([89,212],'connector-bad-index',linked(tag('endCxn',' id="105" idx="4294967296"')),'endCxn');
  bad([89],'connector-inverted',linked(end+start),'stCxn');
  const box=root+'.txSp[0]';
  good([112,113,123],'text-rect',text(),[check(box+'.useSpRect[0]','useSpRect'),check(box+'.txBody[0].p[0].r[0].t[0]','Box East')]);
  good([113,123],'text-transform',text(xfrm),[check(box+'.xfrm[0].ext[0]@cx','400',{unit:'emu'})]);
  bad([112],'text-rect-attr',text(tag('useSpRect',' w="12"')),'useSpRect');
  bad([112],'text-rect-child',text(tag('useSpRect','',point)),'useSpRect');
  bad([113],'text-no-body',tag('txSp','',tag('useSpRect')),'useSpRect');
  bad([113],'text-no-rect',tag('txSp','',inner),'txSp');
  bad([113],'text-double',text(tag('useSpRect')+xfrm),'xfrm');
  const payload=frame+'.graphic[0].graphicData[0]';
  good([95,96,121,123],'frame-graphic',embeddedFrame(),[check(payload+'@uri',tableURI),check(payload+'.tbl[0].tblGrid[0].gridCol[0]@w','3000',{unit:'emu'})]);
  bad([121],'frame-no-graphic',embeddedFrame(''),'xfrm');
  bad([121],'frame-no-transform',tag('graphicFrame','',frameNV+graphic),'graphicFrame');
  return cases;
}

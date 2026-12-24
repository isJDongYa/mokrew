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
import {attr,tag,code} from './drawing-text-cases.mjs';
const wp=(name,body='',props='')=>'<wp:'+name+props+(body?'>'+body+'</wp:'+name+'>':'/>');
const check=(key,expected,extra={})=>({key,expected,...extra});
const initial=(key,expected)=>check(key,expected,{defaulted:true});
const wa=n=>'WA-'+String(n).padStart(3,'0');
const extra=wp('extLst',tag('ext',' uri="urn:word:extra"'));
const properties=tag('extLst','',tag('ext',' uri="urn:word:inside"'));
const point=tag('off',' x="600" y="900"')+tag('ext',' cx="26000" cy="36000"');
const pos=wp('xfrm',point);
const name=n=>wp('cNvPr','',attr('id',n)+attr('name','Spot '+n));
const shapeProperties=wp('spPr',tag('xfrm','',point)+tag('prstGeom',' prst="rect"'));
const textStyle=wp('bodyPr','',attr('anchor','ctr'));
const style=wp('style',tag('lnRef',' idx="1"')+tag('fillRef',' idx="1"')+tag('effectRef',' idx="1"')+tag('fontRef',' idx="minor"'));
const label='<w:p><w:r><w:t>Gate</w:t></w:r><w:r><w:t> East</w:t></w:r></w:p>';
const second='<w:p><w:hyperlink><w:r><w:t>现场</w:t></w:r></w:hyperlink></w:p>';
const box=(content=label,key=undefined)=>wp('txbx',wp('txbxContent',content)+extra,attr('id',key));
const continuation=(id,seq)=>wp('linkedTxbx',extra,attr('id',id)+attr('seq',seq));
const shape=(body='',nv=wp('cNvSpPr'),id='121')=>wp('wsp',name(id)+nv+shapeProperties+style+extra+body+textStyle);
const group=(nodes='',tag='wgp')=>wp(tag,wp('cNvGrpSpPr')+wp('grpSpPr')+nodes+extra);
const ink=(body='',attrs=' r:id="rTidalInk"')=>wp('contentPart',body,attrs);
const nv=body=>wp('nvContentPartPr',body);
const cp=(body='',props='')=>wp('cNvContentPartPr',body,props);
const lock=(attrs='',nodes='')=>tag('cpLocks',attrs,nodes);
const surface=wp('bg',tag('solidFill','',tag('srgbClr',' val="88AA44"'))+tag('effectLst','',tag('blur',' rad="1200"')));
const border=wp('whole',tag('ln',' w="13000"')+tag('effectDag',' type="tree"'));
const canvas=(nodes='')=>wp('wpc',nodes);
const base='wpc.contentPart[0]',slot=base+'.nvContentPartPr[0].cNvContentPartPr[0]';
const common=['noGrp','noSelect','noRot','noChangeAspect','noMove','noResize','noEditPoints',
  'noAdjustHandles','noChangeArrowheads','noChangeShapeType'];
export function wpCases({xml}){
  const cases=[],uri=xml.match(/xmlns:wp="([^"]+)"/u)[1],drawing=xml.match(/xmlns:a="([^"]+)"/u)[1];
  const replace=payload=>xml.replace(/<a:graphicData\b.*?<\/a:graphicData>/su,()=>tag('graphicData',attr('uri',uri),payload));
  const test=(ids,name,payload,reads,error,label)=>cases.push({name:'wp-'+name,xml:replace(payload),ids:ids.map(k=>typeof k==='string'?k:k>31?code(k):wa(k)),wp:true,reads,error,label});
  const add=(ids,name,payload,reads,label)=>test(ids,name,payload,reads,undefined,label);
  const bad=(ids,name,payload,error)=>test(ids,name,payload,undefined,error);
  add([20,21,23,31],'text',shape(box(label+second)),[initial('wsp@normalEastAsianFlow','false'),
    initial('wsp.txbx[0]@id','0'),check('wsp.txbx[0].txbxContent[0]','txbxContent'),
    check('wsp.cNvPr[0]@id','121'),check('wsp.style[0].fontRef[0]@idx','minor'),check('wsp.bodyPr[0]@anchor','ctr')],'Gate East\n现场');
  const table='<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="200"/></w:tblGrid><w:tr><w:tc>'+label+'</w:tc></w:tr></w:tbl>';
  add([20,21],'text-table',shape(box(table,'65535')),[check('wsp.txbx[0]@id','65535')],'Gate East');
  const stream=shape(box(label,'6'))+shape(continuation('6','1'),wp('cNvSpPr'),'122');
  add([20,21,22,23,27,30],'text-sequence',group(stream),[
    check('wgp.wsp[0].txbx[0]@id','6'),check('wgp.wsp[1].linkedTxbx[0]@id','6'),check('wgp.wsp[1].linkedTxbx[0]@seq','1'),
    check('wgp.wsp[1].linkedTxbx[0].extLst[0].ext[0]@uri','urn:word:extra')],'Gate East');
  add([22],'link-max',shape(continuation('65535','65535')),[check('wsp.linkedTxbx[0]@id','65535'),check('wsp.linkedTxbx[0]@seq','65535')]);
  // EG_BlockLevelElts itself admits an empty particle in both editions.
  add([20],'text-no-paragraph',shape(box('')),[check('wsp.txbx[0].txbxContent[0]','txbxContent')]);
  bad([20],'text-run',shape(box('<w:r/>')),'/w:r');
  bad([21],'text-no-content',shape(wp('txbx')),'txbx');
  bad([21],'text-overflow',shape(box(label,'65536')),'txbx');
  bad([21],'text-repeat',shape(wp('txbx',wp('txbxContent',label).repeat(2))),'txbxContent');
  for(const [key,id,seq]of [['no-id',undefined,'1'],['no-seq','2',undefined],['low','0','-1'],['large','65536','1']])
    bad([22],'link-'+key,shape(continuation(id,seq)),'linkedTxbx');
  add([23,31],'connector',wp('wsp',wp('cNvCnPr')+shapeProperties+textStyle,' normalEastAsianFlow="true"'),
    [check('wsp@normalEastAsianFlow','true'),check('wsp.cNvCnPr[0]','cNvCnPr')]);
  bad([23],'two-references',shape(box()+continuation('1','1')),'linkedTxbx');
  bad([23],'missing-pr',wp('wsp',wp('cNvSpPr')+textStyle),'bodyPr');
  bad([23,31],'shape-empty',wp('wsp'),'wsp');
  bad([23],'missing-body',wp('wsp',wp('cNvSpPr')+shapeProperties),'wsp');
  bad([23],'two-nv',shape('',wp('cNvCnPr')+wp('cNvSpPr')),'cNvSpPr');
  bad([31],'wsp-host',wp('wsp',shape()),'wsp');
  const contents=tag('tbl','',tag('tblGrid','',tag('gridCol',' w="10pt"')));
  const graphic=tag('graphic','',tag('graphicData',attr('uri',drawing.replace(/main$/u,'table')),contents));
  const frame=wp('graphicFrame',name('120')+wp('cNvFrPr')+pos+graphic+extra);
  add([24,28],'frame',canvas(frame),[check('wpc.graphicFrame[0].cNvPr[0]@id','120'),
    check('wpc.graphicFrame[0].xfrm[0].off[0]@x','600',{unit:'emu'}),
    check('wpc.graphicFrame[0].graphic[0].graphicData[0].tbl[0].tblGrid[0].gridCol[0]@w','10pt',{unit:'pt'})]);
  for(const [part,piece,expected]of [['label',wp('cNvFrPr')+pos+graphic,'cNvFrPr'],['frame',name('1')+pos+graphic,'xfrm'],
    ['placement',name('1')+wp('cNvFrPr')+graphic,'graphic'],['graphic',name('1')+wp('cNvFrPr')+pos,'graphicFrame']])
    bad([24],'frame-no-'+part,canvas(wp('graphicFrame',piece)),expected);
  add([25,26,86,93],'ink-default',canvas(ink(nv(cp(lock())))),[check(base+'@r:id','rTidalInk'),initial(slot+'@isComment','true'),
    ...common.map(k=>initial(slot+'.cpLocks[0]@'+k,'false'))]);
  add([25,26,86,93],'ink-lock',canvas(ink(nv(name('240')+cp(lock(common.map(k=>attr(k,'true')).join(''),properties)+properties,' isComment="false"'))+
    pos+extra,' r:id="rTidalInk" bwMode="gray"')),[
    check(slot+'@isComment','false'),check(base+'@bwMode','gray'),check(base+'.nvContentPartPr[0].cNvPr[0]@id','240'),
    ...common.map(k=>check(slot+'.cpLocks[0]@'+k,'true')),check(slot+'.cpLocks[0].extLst[0].ext[0]@uri','urn:word:inside')]);
  add([25,26],'ink-no-optional',canvas(ink(nv(''))),[check(base+'@r:id','rTidalInk')]);
  bad([26],'ink-missing-id',canvas(ink('','')),'contentPart');
  bad([26],'ink-placement',canvas(ink(pos+nv(''))),'nvContentPartPr');
  bad([25],'ink-reverse',canvas(ink(nv(cp()+name('3')))),'cNvPr');
  bad([25],'ink-duplicate',canvas(ink(nv(cp()+cp()))),'cNvContentPartPr');
  bad([93],'ink-bad-comment',canvas(ink(nv(cp('',' isComment="bad"')))),'cNvContentPartPr');
  bad([93],'ink-duplicate-lock',canvas(ink(nv(cp(lock()+lock())))),'cpLocks');
  for(const key of common)bad([86],'ink-'+key,canvas(ink(nv(cp(lock(attr(key,'bad')))))),'cpLocks');
  bad([86],'ink-extra-ext',canvas(ink(nv(cp(lock('',properties+properties))))),'extLst');
  const image='<pic:pic><pic:nvPicPr><pic:cNvPr id="123" name="Preview"/><pic:cNvPicPr/></pic:nvPicPr>'+
    '<pic:blipFill><a:blip r:embed="rObservation"/></pic:blipFill><pic:spPr>'+tag('xfrm','',point)+'</pic:spPr></pic:pic>';
  const sub=group(shape('',wp('cNvSpPr'),'201'),'grpSp');
  add([27,30],'group-all',group(shape()+sub+image+ink()+frame),[
    check('wgp.grpSp[0].wsp[0].cNvPr[0]@id','201'),check('wgp.pic[0].nvPicPr[0].cNvPr[0]@id','123'),
    check('wgp.contentPart[0]@r:id','rTidalInk'),check('wgp.graphicFrame[0].cNvPr[0]@id','120')]);
  add([28,29,110,111],'canvas-all',canvas(surface+border+shape()+image+ink()+group(sub)+frame+extra),[
    check('wpc.bg[0].solidFill[0].srgbClr[0]@val','88AA44'),check('wpc.bg[0].effectLst[0].blur[0]@rad','1200'),
    check('wpc.whole[0].ln[0]@w','13000'),check('wpc.whole[0].effectDag[0]@type','tree'),
    check('wpc.wsp[0].cNvPr[0]@id','121'),check('wpc.pic[0].blipFill[0].blip[0]@r:embed','rObservation'),
    check('wpc.contentPart[0]@r:id','rTidalInk'),check('wpc.wgp[0].grpSp[0].wsp[0].cNvPr[0]@id','201'),
    check('wpc.graphicFrame[0].cNvPr[0]@id','120'),check('wpc.extLst[0].ext[0]@uri','urn:word:extra')]);
  add([27,30],'empty-group',group(),[check('wgp.cNvGrpSpPr[0]','cNvGrpSpPr'),check('wgp.grpSpPr[0]','grpSpPr')]);
  add([28,29],'empty-canvas',canvas(),[check('wpc','wpc')]);
  add([110,111],'empty-bg',canvas(wp('bg')+wp('whole')),[check('wpc.bg[0]','bg'),check('wpc.whole[0]','whole')]);
  bad([110],'bg-inverted',canvas(wp('bg',tag('effectLst')+tag('noFill'))),'noFill');
  bad([111],'whole-inverted',canvas(wp('whole',tag('effectLst')+tag('ln'))),'ln');
  bad([27,30],'group-no-properties',wp('wgp',wp('cNvGrpSpPr')),'wgp');
  bad([27],'group-no-flags',wp('wgp',wp('grpSpPr')),'grpSpPr');
  bad([28,29],'inverted',canvas(border+surface),'bg');
  bad([29],'nested-canvas',canvas(canvas()),'wpc');
  bad([30],'nested-group',group(group()),'wgp');
  return cases;
}

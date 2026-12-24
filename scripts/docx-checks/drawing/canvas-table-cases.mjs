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

const frame='lockedCanvas.graphicFrame[0].graphic[0].graphicData[0]';
const root=frame+'.tbl[0]',tp=root+'.tblPr[0]',row=root+'.tr[0]',cell=row+'.tc[0]',cp=cell+'.tcPr[0]';
const gridPath=root+'.tblGrid[0]',style=tp+'.tableStyle[0]',background=style+'.tblBg[0]';
const common=style+'.wholeTbl[0]',cs=common+'.tcStyle[0]',tx=common+'.tcTxStyle[0]';
const check=(key,expected,extra={})=>({key,expected,...extra});
const init=(node,attrs)=>Object.entries(attrs).map(([k,v])=>check(node+'@'+k,v,{defaulted:true}));
const ext=tag('extLst','',tag('ext',' uri="urn:drawing:spare"'));
const body=name=>tag('txBody','',tag('bodyPr')+tag('p','',tag('r','',tag('t','',name))));
const tc=(content='',attrs='')=>tag('tc',attrs,content);
const tr=(cells='',attrs=' h="26000"')=>tag('tr',attrs,cells);
const grid=tag('tblGrid','',tag('gridCol',' w="30000"',ext)+tag('gridCol',' w="4cm"'));
const easy=tag('tblGrid','',tag('gridCol',' w="80000"'));
const property=(nodes='',attrs='')=>tag('tblPr',attrs,nodes);
const coordinates=(a='',rest='')=>easy+tr(tc(tag('tcPr',a,rest)));
const surface=tag('cell3D','',tag('bevel')+tag('lightRig',' rig="chilly" dir="tr"')+ext);
const paint=tag('solidFill','',tag('srgbClr',' val="FF4400"'));
const shapeFill=tag('fill','',paint);
const effect=tag('effect','',tag('effectLst','',tag('blur',' rad="7000"')));
const fillRef=tag('fillRef',' idx="2"'),fxRef=tag('effectRef',' idx="1"');
const textStyle=(attr='',node='')=>tag('tcTxStyle',attr,node);
const boxStyle=nodes=>tag('tcStyle','',nodes);
const definition='{AE11C200-C8B2-45A0-9FCF-D21E9F9A8EAE}';
const styleKeys=' styleId="'+definition+'" styleName="Reed"';
const fullStyle=(node='',attrs=styleKeys)=>property(tag('tableStyle',attrs,node))+easy;
const whole=nodes=>fullStyle(tag('wholeTbl','',nodes));
const inside=nodes=>fullStyle(tag('tblBg','',nodes));
const glyph=tag('font','',tag('latin',' typeface="Arial"')+tag('ea',' typeface="SimSun"')+tag('cs',' typeface=""'));
const fontRef=tag('fontRef',' idx="minor"');
const borderNames=['left','right','top','bottom','insideH','insideV','tl2br','tr2bl'];
const ln=tag('ln',' w="9000"'),lnRef=tag('lnRef',' idx="1"');
const lines=ar=>tag('tcBdr','',borderNames.map((name,i)=>tag(name,'',ar[i%ar.length])).join('')+ext);
const slots=['wholeTbl','band1H','band2H','band1V','band2V','lastCol','firstCol','lastRow','seCell','swCell','firstRow','neCell','nwCell'];
export function tableCases({xml}) {
  const uri=xml.match(/xmlns:a="([^"]+)"/u)[1].replace(/main$/u,'table');
  const head=tag('nvGraphicFramePr','',tag('cNvPr',' id="299" name="Track table"')+tag('cNvGraphicFramePr'));
  const geometry=tag('xfrm','',tag('off',' x="0" y="0"')+tag('ext',' cx="32000" cy="27000"'));
  const embed=payload=>tag('graphicFrame','',head+tag('graphic','',tag('graphicData',attr('uri',uri),payload))+geometry);
  const cases=[];
  const add=(ids,name,body,reads,error,override)=>cases.push({ids:ids.map(code),name:'tbl-'+name,reads,error,
    xml:xml.replace('</lc:lockedCanvas>',()=>(override??embed(tag('tbl','',body)))+'</lc:lockedCanvas>')});
  const bad=(ids,name,body,expected)=>add(ids,name,body,undefined,expected);
  add([268,272,273],'empty',tag('tblGrid'),[check(root,'tbl'),check(gridPath,'tblGrid')]);
  add([267,268,269,270,272,273],'basic',grid+tr(tc(body('North')+tag('tcPr')+ext,' id="N"')+tc(body('South'))+ext)+tr(tc()+tc()),[
    check(frame+'@uri',uri),check(gridPath+'.gridCol[0]@w','30000',{unit:'emu'}),check(gridPath+'.gridCol[0].extLst[0].ext[0]@uri','urn:drawing:spare'),
    check(gridPath+'.gridCol[1]@w','4cm',{unit:'cm'}),check(row+'@h','26000',{unit:'emu'}),
    check(cell+'@id','N'),check(cell+'.txBody[0].p[0].r[0].t[0]','North'),check(row+'.tc[1].txBody[0].p[0].r[0].t[0]','South'),
    ...init(cell,{rowSpan:'1',gridSpan:'1',hMerge:'false',vMerge:'false'}),
  ]);
  add([269,270],'merge',grid+tr(tc(body('Span'),' gridSpan="2" rowSpan="2"')+tc('',' hMerge="true"'))+
    tr(tc('',' vMerge="true"')+tc('',' hMerge="true" vMerge="true"')),[
      check(cell+'@rowSpan','2'),check(cell+'@gridSpan','2'),check(row+'.tc[1]@hMerge','true'),check(root+'.tr[1].tc[0]@vMerge','true')]);
  add([270],'zero-cells',easy+tr('', ' h="10pt"'),[check(row+'@h','10pt',{unit:'pt'})]);
  bad([267,268],'no-width',tag('tblGrid','',tag('gridCol')),'gridCol');
  bad([267],'units',tag('tblGrid','',tag('gridCol',' w="5px"')),'gridCol');
  bad([268],'grid-foreign',tag('tblGrid','',tc()),'tc');
  bad([269],'bad-span',easy+tr(tc('',' gridSpan="bad"')),'tc');
  bad([269],'cell-order',easy+tr(tc(tag('tcPr')+body('Late'))),'txBody');
  bad([270],'no-height',easy+tr(tc(),''),'tr');
  bad([270],'row-inverted',easy+tr(ext+tc()),'tc');
  bad([272,273],'no-grid',tr(tc()),'tr');
  bad([272],'two-grids',grid+easy,'tblGrid');
  add([273],'wrong-host','',undefined,'tbl',tag('tbl','',easy));
  for(const name of ['tr','tc','tbl','p'])bad([273],'wrong-namespace-'+name,easy+'<w:'+name+'/>',name);
  const gap={marL:'91440',marR:'91440',marT:'45720',marB:'45720',vert:'horz',anchor:'t',anchorCtr:'false',horzOverflow:'clip'};
  const opts={marL:'91445',marR:'91455',marT:'45722',marB:'45727',vert:'vert',anchor:'ctr',anchorCtr:'true',horzOverflow:'overflow'};
  add([265],'cell-default',coordinates(),init(cp,gap));
  const headers=tag('headers','',tag('header','','x1')+tag('header','','x2'));
  const edges=['lnL','lnR','lnT','lnB','lnTlToBr','lnBlToTr'];
  const borders=edges.map((e,i)=>tag(e,attr('w',String(100+i)))).join('');
  const full=borders+surface+paint+headers+ext;
  add([265,266,274],'all-properties',coordinates(Object.entries(opts).map(([k,v])=>attr(k,v)).join(''),full),[
    ...Object.entries(opts).map(([k,v])=>check(cp+'@'+k,v)),
    ...edges.map((e,i)=>check(cp+'.'+e+'[0]@w',String(100+i),{unit:'emu'})),
    check(cp+'.headers[0].header[0]','x1'),check(cp+'.headers[0].header[1]','x2'),
    ...init(cp+'.cell3D[0]',{prstMaterial:'plastic'}),check(cp+'.cell3D[0].lightRig[0]@dir','tr'),
    check(cp+'.solidFill[0].srgbClr[0]@val','FF4400'),check(cp+'.extLst[0].ext[0]@uri','urn:drawing:spare')]);
  add([266],'empty-headers',coordinates('',tag('headers')),[check(cp+'.headers[0]','headers')]);
  bad([265],'bad-v',coordinates(' vert="invalid"'),'tcPr');
  bad([265],'property-order',coordinates('',paint+surface),'cell3D');
  bad([266],'headers-wrong',coordinates('',tag('headers','',tag('id'))),'id');
  bad([274],'no-bevel',coordinates('',tag('cell3D')),'cell3D');
  bad([274],'bad-material',coordinates('',tag('cell3D',' prstMaterial="pvc"',tag('bevel'))),'cell3D');
  const flags=['rtl','firstRow','firstCol','lastRow','lastCol','bandRow','bandCol'];
  add([271],'flags',property()+grid,init(tp,Object.fromEntries(flags.map(k=>[k,'false']))));
  const reference=tag('tableStyleId','',definition);
  add([271,272],'flagged',property(paint+tag('effectLst')+reference+ext,flags.map(k=>attr(k,'true')).join(''))+grid,
    [...flags.map(k=>check(tp+'@'+k,'true')),check(tp+'.tableStyleId[0]',definition),check(tp+'.effectLst[0]','effectLst')]);
  bad([271],'bad-id',property(tag('tableStyleId','','invalid'))+grid,'tableStyleId');
  bad([271],'two-styles',property(tag('tableStyle',styleKeys)+reference)+grid,'tableStyleId');
  bad([271],'flags-order',property(tag('effectLst')+paint)+grid,'solidFill');
  add([183,195,275,277,282],'background-paint',inside(shapeFill+effect),[
    check(background+'.fill[0].solidFill[0].srgbClr[0]@val','FF4400'),check(background+'.effect[0].effectLst[0].blur[0]@rad','7000',{unit:'emu'})]);
  add([195,277,282],'background-tree',inside(tag('effect','',tag('effectDag',' type="tree"'))),[
    check(background+'.effect[0].effectDag[0]@type','tree')]);
  add([275,277,282],'background-ref',inside(fillRef+fxRef),[check(background+'.fillRef[0]@idx','2'),check(background+'.effectRef[0]@idx','1')]);
  bad([183],'bg-empty-fill',inside(tag('fill')),'fill');
  bad([183],'bg-dual-fill',inside(tag('fill','',paint+tag('noFill'))),'noFill');
  bad([195],'bg-empty-effect',inside(tag('effect')),'effect');
  bad([195],'bg-two-effects',inside(tag('effect','',tag('effectLst')+tag('effectDag'))),'effectDag');
  bad([275,282],'bg-fill-conflict',inside(shapeFill+fillRef),'fillRef');
  bad([277,282],'bg-effect-conflict',inside(effect+fxRef),'effectRef');
  bad([282],'bg-wrong-order',inside(fxRef+fillRef),'fillRef');
  add([278,280,284],'style-font',whole(textStyle('',glyph+tag('srgbClr',' val="0000FF"')+ext)),
    [...init(tx,{b:'def',i:'def'}),check(tx+'.font[0].ea[0]@typeface','SimSun'),check(tx+'.srgbClr[0]@val','0000FF')]);
  add([278,280],'style-font-ref',whole(textStyle('',fontRef)),[check(tx+'.fontRef[0]@idx','minor')]);
  bad([278,280],'style-font-dual',whole(textStyle('',glyph+fontRef)),'fontRef');
  for(const k of ['b','i']){
    for(const state of ['on','off','def'])add([279,280],k+'-'+state,whole(textStyle(attr(k,state))),[check(tx+'@'+k,state)]);
    bad([279,280],k+'-bad',whole(textStyle(attr(k,'auto'))),'tcTxStyle');
  }
  for(const [name,kind,key,val]of [['direct',ln,'ln[0]@w','9000'],['ref',lnRef,'lnRef[0]@idx','1']]){
    add([276,281,283],'borders-'+name,whole(boxStyle(lines([kind])+fillRef+surface)),
      [...borderNames.map(n=>check(cs+'.tcBdr[0].'+n+'[0].'+key,val)),check(cs+'.fillRef[0]@idx','2')]);
  }
  add([275,283],'style-cell',whole(boxStyle(shapeFill)),[check(cs+'.fill[0].solidFill[0].srgbClr[0]@val','FF4400')]);
  bad([276,281],'bad-line',whole(boxStyle(tag('tcBdr','',tag('top')))),'top');
  bad([276,281],'two-lines',whole(boxStyle(tag('tcBdr','',tag('top','',ln+lnRef)))),'lnRef');
  bad([281],'border-order',whole(boxStyle(tag('tcBdr','',tag('bottom','',ln)+tag('left','',lnRef)))),'left');
  bad([283],'bad-style-order',whole(boxStyle(surface+fillRef)),'fillRef');
  bad([284],'bad-style',whole(boxStyle(fillRef)+textStyle()),'tcTxStyle');
  const entries=slots.map((name,i)=>tag(name,'',textStyle()+boxStyle(tag('fillRef',attr('idx',String(i)))))).join('');
  add([284,285],'all-slots',fullStyle(tag('tblBg')+entries+ext),[
    check(style+'@styleName','Reed'),check(style+'@styleId',definition),
    ...slots.map((slot,i)=>check(style+'.'+slot+'[0].tcStyle[0].fillRef[0]@idx',String(i)))]);
  bad([285],'style-no-id',fullStyle('',' styleName="Missing"'),'tableStyle');
  bad([285],'style-no-name',fullStyle('',attr('styleId',definition)),'tableStyle');
  bad([285],'style-repeat',fullStyle(entries+tag('nwCell')),'nwCell');
  return cases;
}

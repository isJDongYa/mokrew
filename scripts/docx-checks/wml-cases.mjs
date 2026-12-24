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
import { packageFile } from '../document-check.mjs';
// Per-declaration WML witnesses. Always instantiate a real parent chain,
// including all required siblings. An invalid row changes a single constraint.
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import {unzipSync,strFromU8} from 'fflate';
import {paragraph} from '../docx-wml-roots.mjs';

const w=(name,attrs={},inner='')=>'<w:'+name+Object.entries(attrs).map(([key,value])=>' '+(key.includes(':')?'':'w:')+key+'="'+value+'"').join('')+
  (inner?'>'+inner+'</w:'+name+'>':'/>');
const val=(name,value)=>w(name,{val:value});
const inside=(tag,child)=>w(tag,{},child);
const txt=t=>inside('t',t);
const token='<w:r><w:t>North</w:t></w:r>';
const para=fragment=>inside('p',fragment+token);
const props=fragment=>para(inside('pPr',fragment));
const run=fragment=>para(inside('r',fragment+txt('Axis')));
const runProps=fragment=>run(inside('rPr',fragment));
const sect=fragment=>paragraph+inside('sectPr',fragment);
const slot=(name,host)=>fragment=>host(inside(name,fragment));
const doc=fragment=>({root:'document',inner:inside('body',fragment)});
const rootPart=root=>inner=>({root,inner});
const setting=rootPart('settings'),web=rootPart('webSettings');
function schema(family){
  const path=packageFile('document/assets/ooxml-schemas/OfficeOpenXML-XMLSchema-')+
    (family==='strict'?'Strict':'Transitional')+'.zip';
  const xsd=strFromU8(unzipSync(readFileSync(path))['wml.xsd']);
  return type=>{
    const token='<xsd:simpleType name="ST_'+type+'">';
    const block=xsd.split(token)[1]?.split('</xsd:simpleType>')[0];
    assert.ok(block,'no ST_'+type+' in '+family);
    const items=[...block.matchAll(/<xsd:enumeration value="([^"]+)"/gu)].map(m=>m[1]);
    assert.ok(items.length);
    return items;
  };
}

export function casesFor(suite,family){
  const rows=[],strict=family==='strict',values=schema(family);
  const add=(ids,label,fragment,ok=true,iso=ok)=>{
    const node=typeof fragment==='string'?doc(fragment):fragment;
    rows.push({...node,ids:[ids].flat(),label,ok,iso});
  };
  const seq=(ids,host,sequence,empty=true)=>{
    const items=Object.entries(sequence);
    add(ids,'empty',host(''),empty);
    add(ids,'all in order',host(items.map(e=>e[1]).join('')));
    add(ids,'unexpected child',host(w('bad')),false);
    for(const [i,[name,xml]] of items.entries()){
      add(ids,name+' alone',host(xml));
      add(ids,name+' twice',host(xml+xml),false);
      if(i)add(ids,name+' reversed',host(xml+items[i-1][1]),false);
    }
  };
  const attrs=(ids,host,tag,required={},optional={},bad={},child='')=>{
    const go=(label,data,valid=true)=>add(ids,tag+' '+label,host(w(tag,data,child)),valid);
    const full={...required,...optional};
    go('minimal',required);
    go('explicit',full);
    go('undeclared',{...full,unexpected:'0'},false);
    for(const key of Object.keys(required)){
      const omit={...full};delete omit[key];go('omit required '+key,omit,false);
    }
    for(const [key,value] of Object.entries(optional))go('only '+key,{...required,[key]:value});
    for(const [key,v] of Object.entries(bad)){
      assert.ok(Object.hasOwn(full,key),tag+' '+key);
      go('bad '+key,{...full,[key]:v},false);
    }
  };
  const scalar=(id,tag,host,good,bad)=>{
    for(const v of good)add(id,tag+' '+JSON.stringify(v),host(v));
    for(const v of bad)add(id,tag+' reject '+JSON.stringify(v),host(v),false);
  };
  const enumeration=(id,type,host)=>{
    const tokens=values(type);
    scalar(id,'ST_'+type,host,tokens,['__invalid__']);
    if(strict&&['Jc','TabJc'].includes(type))scalar(id,type+' transitional only',host,[],['left','right']);
  };
  const required=(id,host,tag,value,bad='__invalid__')=>attrs(id,host,tag,{val:value},{},bad===null?{}:{val:bad});
  const via=(host,tag,key='val',others={})=>v=>host(w(tag,{...others,[key]:v}));
  const uint=['0','1','+20','65535'],uintBad=['-1','1.5','12mm','q'];
  const decimal=['-9','0','+4','012','2147483648'],numBad=['1.5','12pt','a',''];
  const hex=(n)=>[['00'.repeat(n),'aF'.repeat(n)],['','0'.repeat(n*2-1),'00'.repeat(n+1),'GG'.repeat(n)]];
  const border={color:'005AAB',themeColor:'accent2',themeTint:'8a',themeShade:'ca',sz:6,space:3,shadow:1,frame:0};
  const badBorder={val:'thin?',color:'cc',themeColor:'accent8',themeTint:'8',themeShade:'00cc',sz:-1,space:-1,shadow:'y',frame:'n'};

  if(suite==='format'){
    attrs(27,runProps,'bdr',{val:'single'},border,badBorder);
    attrs(29,run,'br',{}, {type:'page',clear:'all'},{type:'top',clear:'bottom'});
    attrs(37,runProps,'color',{val:'204080'},{themeColor:'dark2',themeTint:'44',themeShade:'AA'},
      {val:'0000',themeColor:'accent7',themeTint:'101',themeShade:'xyz'});
    attrs(78,runProps,'eastAsianLayout',{}, {id:5,combine:1,combineBrackets:'square',vert:0,vertCompress:1},
      {id:'a',combine:'maybe',combineBrackets:'brace',vert:'x',vertCompress:3});
    required(82,runProps,'em','dot');
    add(83,'empty tab',run(w('tab')));add(83,'tab text',run(inside('tab','extra')),false);
    add(83,'tab child',run(inside('tab',w('tab'))),false);add(83,'tab attribute',run(val('tab','x')),false);
    attrs(93,runProps,'fitText',{val:'1200'},{id:'3'},{val:-1,id:'none'});
    attrs(104,props,'framePr',{}, {dropCap:'drop',lines:3,w:1200,h:720,vSpace:100,hSpace:200,wrap:'around',
      hAnchor:'text',vAnchor:'margin',x:-30,xAlign:'left',y:-40,yAlign:'top',hRule:'exact',anchorLock:1},
      {dropCap:'bad',lines:'b',w:-3,h:-2,vSpace:-1,hSpace:-5,wrap:'over',hAnchor:'x',vAnchor:'y',x:'zz',y:'z',hRule:'auto?',anchorLock:7});
    required(121,runProps,'highlight','yellow');
    required(122,runProps,'sz','24');
    const side={start:100,startChars:200,end:300,endChars:400,hanging:120,hangingChars:180,firstLine:40,firstLineChars:60};
    const legacy={left:100,leftChars:200,right:300,rightChars:400};
    const ind={...side,...strict?{}:legacy};
    attrs(124,props,'ind',{},ind,Object.fromEntries(Object.keys(ind).map(k=>[k,'abc'])));
    if(strict)for(const k of Object.keys(legacy))add(124,'T only '+k,props(w('ind',{[k]:20})),false);
    required(125,props,'jc','start');
    attrs(129,runProps,'lang',{}, {val:'en-US',eastAsia:'zh-CN',bidi:'ar-SA'});
    attrs(164,runProps,'b',{}, {val:0},{val:2});
    for(const v of ['true','false','1','0','on','off'])add(164,'b '+v,runProps(val('b',v)),!strict||!['on','off'].includes(v));
    const ptab={alignment:'center',relativeTo:'margin',leader:'dot'};
    attrs(173,run,'ptab',ptab,{}, {alignment:'justify',relativeTo:'page',leader:'space'});
    required(232,runProps,'position','-3');
    required(233,runProps,'spacing','-120');
    attrs(238,props,'spacing',{}, {before:30,beforeLines:25,beforeAutospacing:0,after:60,afterLines:10,afterAutospacing:1,line:285,lineRule:'auto'},
      {before:-1,beforeLines:'xx',beforeAutospacing:2,after:-1,afterLines:'xx',afterAutospacing:2,line:'2px',lineRule:'other'});
    required(239,props,'pStyle','Station',null);
    attrs(244,run,'sym',{}, {font:'Symbol',char:'F020'},{char:'FFF'});
    const tab=slot('tabs',props);
    attrs(245,tab,'tab',{val:'start',pos:1000},{leader:'dot'},{val:'tab',pos:'x',leader:'tab'});
    const stop=pos=>w('tab',{val:'start',pos});
    for(const n of [0,1,2,64,65])add(246,'tabs '+n,tab(Array.from({length:n},(_,i)=>stop(i*120)).join('')),n>0);
    add(246,'tabs unexpected',tab(w('jc')),false);
    required(275,props,'textAlignment','center');
    required(277,runProps,'effect','shimmer');
    required(279,props,'textboxTightWrap','allLines');
    attrs(290,runProps,'u',{}, {val:'wave',color:'2468ab',themeColor:'accent5',themeTint:'8a',themeShade:'00'},
      {val:'solid',color:'xx',themeColor:'fake',themeTint:'fff',themeShade:'0000'});
    required(293,runProps,'vertAlign','superscript');
    for(const [id,type,host] of [
      [301,'Border',via(runProps,'bdr')],[302,'BrClear',via(run,'br','clear')],[303,'BrType',via(run,'br','type')],
      [308,'CombineBrackets',via(runProps,'eastAsianLayout','combineBrackets')],[320,'DropCap',via(props,'framePr','dropCap')],
      [324,'Em',via(runProps,'em')],[335,'HAnchor',via(props,'framePr','hAnchor')],[339,'HexColorAuto',via(runProps,'color')],
      [340,'HighlightColor',via(runProps,'highlight')],[344,'Jc',via(props,'jc')],[348,'LineSpacingRule',via(props,'spacing','lineRule')],
      [363,'PTabAlignment',via(run,'ptab','alignment',ptab)],[364,'PTabLeader',via(run,'ptab','leader',ptab)],[365,'PTabRelativeTo',via(run,'ptab','relativeTo',ptab)],
      [385,'TabJc',via(tab,'tab','val',{pos:'1'})],[386,'TabTlc',via(tab,'tab','leader',{val:'center',pos:200})],
      [392,'TextAlignment',via(props,'textAlignment')],[394,'TextEffect',via(runProps,'effect')],[398,'TextboxTightWrap',via(props,'textboxTightWrap')],
      [400,'ThemeColor',via(runProps,'color','themeColor',{val:'auto'})],[402,'Underline',via(runProps,'u')],
      [404,'VAnchor',via(props,'framePr','vAnchor')],[408,'Wrap',via(props,'framePr','wrap')],
    ])enumeration(id,type,host);
    required(52,props,'outlineLvl',0);
    scalar(310,'decimal',via(props,'outlineLvl'),decimal,numBad);
    scalar(323,'eighth point',via(runProps,'bdr','sz',{val:'single'}),uint,uintBad);
    scalar(372,'points',via(runProps,'bdr','space',{val:'single'}),uint,uintBad);
    scalar(338,'color',via(runProps,'color'),['000000','fFaABb','auto'],['FF','00112233','-','Auto','#f00']);
    scalar(342,'hps',via(runProps,'sz'),[...uint,'10pt','0.5in','14mm'],['-1','-0.5cm','2.4','23px']);
    scalar(380,'hex2',via(run,'sym','char'),...hex(2));
    scalar(381,'signed hps',via(runProps,'position'),[...decimal,'-0.5cm','10pt'],['x','12px','4.2']);
    scalar(382,'signed twips',via(runProps,'spacing'),[...decimal,'-0.5cm','10pt'],['x','12px','4.2']);
    scalar(401,'hex1',via(runProps,'color','themeShade',{val:'auto'}),...hex(1));
  }
  if(suite==='section'){
    const margin={top:720,right:1440,bottom:-480,left:1440,header:360,footer:360,gutter:0};
    const edge=pos=>w(pos,{val:'single'});
    const id={'r:id':'rId8'};
    const borders=slot('pgBorders',sect);
    const docGrid={type:'lines',linePitch:325,charSpace:-15};
    const normalBorder={val:'double'};
    const cols=slot('cols',sect),line=w('col',{w:3600,space:180});
    attrs(39,cols,'col',{}, {w:'3200',space:'90'},{w:-1,space:-1});
    attrs(40,sect,'cols',{}, {equalWidth:'true',num:'2',space:'200',sep:'1'},{equalWidth:3,num:'x',space:-1,sep:3},line+line);
    for(const n of [0,1,2,44,45,46])add(40,'columns '+n,cols(line.repeat(n)),n<=45);
    add(40,'unexpected column',cols(w('p')),false);
    attrs(59,sect,'docGrid',{},docGrid,{type:'y',linePitch:'bad',charSpace:'4pt'});
    attrs(133,sect,'lnNumType',{}, {countBy:2,start:0,distance:120,restart:'continuous'},
      {countBy:'a',start:'a',distance:-1,restart:'x'});
    for(const [n,side,extra] of [[28,'bottom',{'r:bottomLeft':'a','r:bottomRight':'b'}],
      [280,'top',{'r:topLeft':'a','r:topRight':'b'}],[174,'left',{}],[174,'right',{}]]){
      attrs(n,borders,side,normalBorder,{...id,...border,...extra},badBorder);
      add(n,side+' unexpected link',borders(w(side,{...normalBorder,'r:unknown':'a'})),false);
    }
    attrs(175,sect,'pgBorders',{}, {zOrder:'back',display:'firstPage',offsetFrom:'page'},
      {zOrder:'x',display:'x',offsetFrom:'x'});
    seq(175,borders,Object.fromEntries(['top','left','bottom','right'].map(n=>[n,edge(n)])));
    attrs(176,sect,'pgMar',margin,{},Object.fromEntries(Object.keys(margin).map(k=>[k,'no'])));
    add(177,'fmt decimalFullWidth2',sect(w('pgNumType',{fmt:'decimalFullWidth2'})),true,!strict);
    attrs(177,sect,'pgNumType',{}, {fmt:'decimal',start:5,chapStyle:2,chapSep:'colon'},{fmt:'x',start:'x',chapStyle:'x',chapSep:'x'});
    attrs(178,sect,'pgSz',{}, {w:12240,h:15840,orient:'portrait',code:1},{w:-5,h:-1,orient:'x',code:'x'});
    attrs(180,sect,'paperSrc',{}, {first:1,other:2},{first:'x',other:'x'});
    attrs(228,sect,'type',{}, {val:'continuous'},{val:'column'});
    for(const [n,type,tag,k] of [[305,'ChapterSep','pgNumType','chapSep'],[314,'DocGrid','docGrid','type'],
      [347,'LineNumberRestart','lnNumType','restart'],[366,'PageBorderDisplay','pgBorders','display'],
      [367,'PageBorderOffset','pgBorders','offsetFrom'],[368,'PageBorderZOrder','pgBorders','zOrder'],
      [369,'PageOrientation','pgSz','orient'],[378,'SectionMark','type','val']])enumeration(n,type,via(sect,tag,k));
    const revision={author:'Editor',id:'12'};
    const prev=fragment=>sect(w('sectPrChange',revision,inside('sectPr',fragment)));
    const rsids={rsidRPr:'ABCDEF00',rsidDel:'01020304',rsidR:'AE1234BD',rsidSect:'FEFEFEFE'};
    const badRsids=Object.fromEntries(Object.keys(rsids).map(k=>[k,'AB1234']));
    attrs(435,f=>paragraph+f,'sectPr',{},rsids,badRsids);
    attrs([226,435],f=>sect(w('sectPrChange',revision,f)),'sectPr',{},rsids,badRsids);
    scalar(350,'rsidSect',v=>paragraph+w('sectPr',{rsidSect:v}),...hex(4));
    const refs=['headerReference','footerReference'];
    for(const type of refs){
      attrs(118,sect,type,{...id,type:'default'}, {},{type:'x'});
      enumeration(336,'HdrFtr',via(sect,type,'type',id));
      for(const n of [0,1,2,6,7])add(419,type+' '+n,sect(w(type,{...id,type:'default'}).repeat(n)),n<=6);
    }
    const all=refs.flatMap((name,i)=>['default','even','first'].map((type,j)=>w(name,{'r:id':'s'+i+j,type}))).join('');
    const change=w('sectPrChange',revision,w('sectPr'));
    const contents={footnotePr:w('footnotePr'),endnotePr:w('endnotePr'),type:val('type','continuous'),pgSz:w('pgSz'),
      pgMar:w('pgMar',margin),paperSrc:w('paperSrc'),pgBorders:w('pgBorders'),lnNumType:w('lnNumType'),
      pgNumType:w('pgNumType'),cols:w('cols'),formProt:w('formProt'),vAlign:val('vAlign','top'),noEndnote:w('noEndnote'),
      titlePg:w('titlePg'),textDirection:val('textDirection',strict?'lr':'lrTb'),bidi:w('bidi'),
      rtlGutter:w('rtlGutter'),docGrid:w('docGrid',docGrid),printerSettings:w('printerSettings',id)};
    seq([225,433],sect,contents);
    seq(226,prev,contents);
    add([225,419],'all refs contents change',sect(all+Object.values(contents).join('')+change));
    add([225,419],'refs too late',sect(w('type')+all),false);
    add(225,'duplicate change',sect(change+change),false);
    add(225,'change too early',sect(change+w('type')),false);
    add(226,'snapshot excludes references',prev(all),false);
    add(226,'snapshot excludes nested change',prev(change),false);
    for(const [tag,docId,sectId,posId,enumId,pos] of [['footnote',108,113,112,334,'pageBottom'],['endnote',79,81,80,322,'sectEnd']]){
      const name=tag+'Pr',host=slot(name,sect),props=slot(name,setting);
      const bits={pos:val('pos',pos),numFmt:val('numFmt','decimal'),numStart:val('numStart',1),numRestart:val('numRestart','eachSect')};
      seq([sectId,418],host,bits);
      seq(docId,props,bits);
      const sep=i=>w(tag,{id:i});
      for(const n of [0,1,2,3,4])add(docId,tag+' separators '+n,props(Object.values(bits).join('')+
        Array.from({length:n},(_,i)=>sep(i)).join('')),n<=3);
      add(docId,'separator too early',props(sep(1)+bits.numStart),false);
      attrs(111,props,tag,{id:3},{},{id:'x'});
      attrs(110,x=>x.includes('w:id=')?run(x):inside('p',inside('r',x))+paragraph,tag+'Reference',{id:18},{customMarkFollows:1},{id:'q',customMarkFollows:'x'});
      required(posId,host,'pos',pos);
      required(157,host,'numRestart','eachSect');
      enumeration(enumId,tag==='footnote'?'FtnPos':'EdnPos',via(host,'pos'));
      enumeration(375,'RestartNumber',via(host,'numRestart'));
    }
  }
  if(suite==='paragraph'){
    const revision={id:'19',author:'Inspector'};
    const change=w('pPrChange',revision,inside('pPr',w('keepNext')));
    const stop=w('tab',{val:'start',pos:720});
    const edgeNames=['top','left','bottom','right','between','bar'];
    seq(167,slot('pBdr',props),Object.fromEntries(edgeNames.map(k=>[k,val(k,'single')])));
    const base={pStyle:val('pStyle','Station'),keepNext:w('keepNext'),keepLines:w('keepLines'),
      pageBreakBefore:w('pageBreakBefore'),framePr:w('framePr'),widowControl:w('widowControl'),numPr:w('numPr'),
      suppressLineNumbers:w('suppressLineNumbers'),pBdr:w('pBdr'),shd:val('shd','clear'),tabs:inside('tabs',stop),
      ...Object.fromEntries(['suppressAutoHyphens','kinsoku','wordWrap','overflowPunct','topLinePunct','autoSpaceDE','autoSpaceDN',
        'bidi','adjustRightInd','snapToGrid','spacing','ind','contextualSpacing','mirrorIndents','suppressOverlap'].map(k=>[k,w(k)])),
      jc:val('jc','start'),textDirection:val('textDirection',strict?'lr':'lrTb'),textAlignment:val('textAlignment','auto'),
      textboxTightWrap:val('textboxTightWrap','none'),outlineLvl:val('outlineLvl',1),divId:val('divId',4),cnfStyle:w('cnfStyle',{firstRow:1})};
    assert.equal(Object.keys(base).length,33);
    seq([168,169],props,base);
    seq(168,props,{cnfStyle:base.cnfStyle,rPr:w('rPr'),sectPr:w('sectPr'),pPrChange:change});
    add(168,'all inherited then extension',props(Object.values(base).join('')+w('rPr')+w('sectPr')+change));
    const general=x=>({root:'styles',inner:w('style',{type:'paragraph',styleId:'Station'},inside('pPr',x))});
    seq(172,general,{keepLines:w('keepLines'),cnfStyle:base.cnfStyle,pPrChange:change});
    add(172,'all inherited then change',general(Object.values(base).join('')+change));
    for(const k of ['rPr','sectPr'])add(172,'exclude '+k,general(w(k)),false);
    const mark=w('bookmarkEnd',{id:51}),tok=inside('r',txt('Axis')),pr=w('pPr');
    const inP=inner=>inside('p',inner)+paragraph;
    const inR=inner=>inP(inside('r',inner));
    const lemma={element:'station',uri:'urn:station'};
    const members={customXml:w('customXml',lemma,tok),smartTag:w('smartTag',lemma,tok),
      sdt:inside('sdt',inside('sdtContent',tok)),dir:w('dir',{val:'ltr'},tok),bdo:w('bdo',{val:'rtl'},tok),
      r:tok,bookmarkEnd:mark,ins:w('ins',revision,tok),fldSimple:w('fldSimple',{instr:' PAGE '},tok),
      hyperlink:w('hyperlink',{anchor:'Top'},tok),subDoc:w('subDoc',{'r:id':'ref'})};
    for(const [k,v] of Object.entries(members)){
      add([166,421],k+' once',inP(v));
      add([166,421],k+' repeated',inP(pr+v.repeat(3)));
    }
    for(const [x,label,ok] of [['','empty',true],[pr,'pPr only',true],[pr+pr,'duplicate pPr',false],
      [tok+pr,'late pPr',false],[w('bad'),'unknown',false],[Object.values(members).join(''),'choice interleaving',true]]){
      add([166,421],label,inP(x),ok);
    }
    const marks={rsidRPr:'AABBCCDD',rsidR:'DDFF8899',rsidDel:'00000000'};
    const invalid={rsidRPr:'xxx',rsidDel:'88',rsidR:'xyz'};
    attrs(166,f=>f+paragraph,'p',{}, {...marks,rsidP:'00112233',rsidRDefault:'AABBCCDD'},{...invalid,rsidP:'x',rsidRDefault:'00'},tok);
    attrs(192,inP,'r',{},marks,invalid,txt('Axis'));
    const rubyData={rubyAlign:val('rubyAlign','center'),hps:val('hps',12),hpsRaise:val('hpsRaise',18),hpsBaseText:val('hpsBaseText',24),lid:val('lid','zh-CN')};
    const propsXml=Object.values(rubyData).join('');
    const ruby={rubyPr:inside('rubyPr',propsXml),rt:inside('rt',tok),rubyBase:inside('rubyBase',tok)};
    const rubyHost=x=>inR(inside('ruby',x)),rPr=x=>rubyHost(inside('rubyPr',x)+ruby.rt+ruby.rubyBase);
    for(const [id,required,host] of [[202,ruby,rubyHost],[205,rubyData,rPr]]){
      const parts=Object.values(required);add(id,'required',host(parts.join('')));
      add(id,'empty',host(''),false);add(id,'foreign',host(parts.join('')+w('other')),false);
      parts.forEach((v,i)=>{
        add(id,'omit '+i,host(parts.filter((_,j)=>j!==i).join('')),false);
        add(id,'repeat '+i,host(parts.map((x,j)=>i===j?x+x:x).join('')),false);
        if(i){const copy=parts.slice();copy.splice(i-1,2,v,parts[i-1]);add(id,'reverse '+i,host(copy.join('')),false)}
      });
    }
    add(205,'dirty',rPr(propsXml+w('dirty')));
    add(205,'dirty twice',rPr(propsXml+w('dirty').repeat(2)),false);
    add(205,'dirty first',rPr(w('dirty')+propsXml),false);
    const align=x=>rPr(x+Object.values(rubyData).slice(1).join(''));
    required(203,align,'rubyAlign','center');enumeration(376,'RubyAlign',via(align,'rubyAlign'));
    required(128,x=>rPr(Object.values(rubyData).slice(0,-1).join('')+x),'lid','ja-JP',null);
    for(const rt of [true,false]){
      const rubyContent=x=>rubyHost(ruby.rubyPr+(rt?inside('rt',x)+ruby.rubyBase:ruby.rt+inside('rubyBase',x)));
      for(const [label,body] of Object.entries({empty:'',tok,mark,runLevel:members.ins,runs:tok.repeat(3),mixed:tok+mark+members.ins})){
        add([204,430],(rt?'rt ':'rubyBase ')+label,rubyContent(body));
      }
      add([204,430],(rt?'rt ':'rubyBase ')+'unexpected',rubyContent(w('p')),false);
    }
    const ref={id:18};
    const simple=['noBreakHyphen','softHyphen','dayShort','monthShort','yearShort','dayLong','monthLong','yearLong',
      'annotationRef','footnoteRef','endnoteRef','separator','continuationSeparator','sym','pgNum','cr','tab','object','drawing','lastRenderedPageBreak'];
    const inner={br:w('br'),t:txt('Axis'),contentPart:w('contentPart',{'r:id':'ref'}),
      delText:inside('delText','a'),instrText:inside('instrText','x'),delInstrText:inside('delInstrText','x'),
      ...Object.fromEntries(simple.map(n=>[n,w(n)])),fldChar:w('fldChar',{fldCharType:'end'}),
      ruby:inside('ruby',Object.values(ruby).join('')),footnoteReference:w('footnoteReference',ref),endnoteReference:w('endnoteReference',ref),
      commentReference:w('commentReference',ref),ptab:w('ptab',{alignment:'left',relativeTo:'margin',leader:'dot'}),pict:w('pict')};
    assert.equal(Object.keys(inner).length,33);
    for(const [name,v] of Object.entries(inner)){
      const ok=!(strict&&name==='pict');
      add([192,431],name,inR(v),ok);
      add([192,431],name+' repeat',inR(w('rPr')+v.repeat(2)),ok);
    }
    for(const [label,fragment,ok] of [['empty','',true],['rPr only',w('rPr'),true],['late rPr',txt('a')+w('rPr'),false],
      ['rPr twice',w('rPr').repeat(2),false],['bad child',w('p'),false],['mixed',w('rPr')+txt('x')+w('br')+w('tab')+txt('y'),true]]){
      add([192,431],label,inR(fragment),ok);
    }
    for(const tag of ['t','delText','instrText','delInstrText','fldData']){
      const host=tag==='fldData'?x=>inP(w('fldSimple',{instr:' PAGE '},x)):inR;
      if(strict&&tag==='fldData'){add(274,'fldData T only',host(inside('fldData','x')),false);continue}
      attrs(274,host,tag,{}, {'xml:space':'preserve'},{'xml:space':'trim'},'  axis  ');
      add(274,tag+' default',host(w(tag,{'xml:space':'default'},'a')));
      add(274,tag+' child',host(inside(tag,w('tab'))),false);
    }
    for(const [id,tag] of [[23,'bdo'],[54,'dir']]){
      attrs(id,inP,tag,{}, {val:'rtl'},{val:'top'},tok);
      add(id,'empty',inP(w(tag)));add(id,'multiple',inP(inside(tag,tok+members.hyperlink+mark)));
      add(id,'unexpected',inP(inside(tag,w('p'))),false);
      enumeration(312,'Direction',via(inP,tag));
    }
    attrs(123,inP,'hyperlink',{}, {anchor:'Station',tgtFrame:'_top',tooltip:'Label',docLocation:'A',history:1,'r:id':'ref'},{history:2},tok);
    add(123,'empty',inP(w('hyperlink')));
    add(123,'mixed',inP(inside('hyperlink',tok+mark+members.sdt)));
    add(123,'unexpected',inP(inside('hyperlink',w('p'))),false);
    attrs(234,inP,'fldSimple',{instr:' PAGE '},{fldLock:1,dirty:1},{fldLock:2,dirty:2},tok);
    const fld=x=>inP(w('fldSimple',{instr:' PAGE '},x));
    add(234,'empty',fld(''));add(234,'data then results',fld(w('fldData')+tok+tok),!strict);
    add(234,'repeated results',fld(tok.repeat(3)));
    add(234,'data twice',fld(w('fldData').repeat(2)),false);add(234,'data at end',fld(tok+w('fldData')),false);
  }
  if(suite==='settings'){
    const names = type=>{
      const xsd=strFromU8(unzipSync(readFileSync(packageFile('document/assets/ooxml-schemas/OfficeOpenXML-XMLSchema-')+
        (strict?'Strict':'Transitional')+'.zip'))['wml.xsd']);
      return [...xsd.split('<xsd:complexType name="CT_'+type+'">')[1].split('</xsd:complexType>')[0]
        .matchAll(/<xsd:element name="([^"]+)"/gu)].map(m=>m[1]);
    };
    const compat=slot('compat',setting);
    const options=names('Compat');assert.equal(options.pop(),'compatSetting');
    seq(43,compat,Object.fromEntries(options.map(name=>[name,w(name)])));
    add(43,'many compatSettings',compat(w('compatSetting').repeat(4)));
    add(43,'wrong order',compat(w('compatSetting')+w('spaceForUL')),false);
    attrs(44,compat,'compatSetting',{}, {name:'compatibilityMode',uri:'urn:test',val:'15'});
    const docs=slot('docVars',setting),rsids=slot('rsids',setting);
    required(34,setting,'characterSpacingControl','doNotCompress');
    attrs(38,setting,'clrSchemeMapping',{}, {bg1:'dark1',t1:'light1',bg2:'light2',t2:'dark2',
      accent1:'accent2',accent2:'accent1',accent3:'accent4',accent4:'accent3',accent5:'accent6',accent6:'accent5',
      hyperlink:'followedHyperlink',followedHyperlink:'hyperlink'}, {accent1:'x',t2:'z'});
    required(53,setting,'summaryLength','55%');
    const variable=w('docVar',{name:'field',val:'kept'}),rs=val('rsid','AABBCCDD'),head=val('rsidRoot','AABBDD00');
    for(const n of [0,1,2,10]){
      add(74,'variables '+n,docs(variable.repeat(n)));add(71,'rsids '+n,rsids(head+rs.repeat(n)));
      add(71,'rsids without root '+n,rsids(rs.repeat(n)));
    }
    add(71,'root twice',rsids(head+head),false);add(71,'root after',rsids(rs+head),false);
    add(74,'unexpected variable',docs(w('var')),false);
    required(72,setting,'documentType','letter',null);
    attrs(73,docs,'docVar',{name:'field',val:'kept'});
    for(const name of ['noLineBreaksBefore','noLineBreaksAfter'])attrs(127,setting,name,{lang:'zh-CN',val:'。'});
    required(135,rsids,'rsid','ABCDEF01');required(135,rsids,'rsidRoot','ABCDEF01');
    attrs(190,setting,'proofState',{}, {spelling:'clean',grammar:'dirty'},{spelling:'x',grammar:'x'});
    attrs(197,setting,'readModeInkLockDown',{actualPg:1,w:512,h:640,fontSz:'100%'},{},{actualPg:'x',w:-1,h:-1,fontSz:'x'});
    attrs(207,setting,'saveThroughXslt',{}, {'r:id':'rTransform',solutionID:'template'});
    attrs(237,setting,'smartTagType',{}, {namespaceuri:'urn:key',name:'Station',url:'local'});
    const flags=['allStyles','customStyles','latentStyles','stylesInUse','headingStyles','numberingStyles','tableStyles',
      'directFormattingOnRuns','directFormattingOnParagraphs','directFormattingOnNumbering','directFormattingOnTables','clearFormatting',
      'top3HeadingStyles','visibleStyles','alternateStyleNames'];
    attrs(241,setting,'stylePaneFormatFilter',{},Object.fromEntries([...flags.map(n=>[n,1]),...strict?[]:[['val','00A1']]]),
      {allStyles:'x',numberingStyles:2,...strict?{}:{val:'0'}});
    if(strict)add(241,'T only val',setting(val('stylePaneFormatFilter','00AB')),false);
    required(242,setting,'stylePaneSortMethod','name');
    required(288,setting,'defaultTabStop',720);
    required(295,setting,'view','print');
    attrs(298,setting,'activeWritingStyle',{lang:'zh-CN',vendorID:'local',dllVersion:'2',checkStyle:1,appName:'Styles'},
      {nlCheck:0},{checkStyle:2,nlCheck:'x'});
    attrs(299,setting,'zoom',{percent:'110%'},{val:'textFit'},{val:'x',percent:'20px'});
    for(const [n,type,host] of [[306,'CharacterSpacing',via(setting,'characterSpacingControl')],
      [373,'Proof',via(setting,'proofState','spelling')],[383,'StyleSort',via(setting,'stylePaneSortMethod')],
      [406,'View',via(setting,'view')],[407,'WmlColorSchemeIndex',via(setting,'clrSchemeMapping','accent3')],
      [409,'Zoom',via(setting,'zoom','val',{percent:'100%'})]])enumeration(n,type,host);
    scalar(311,'percent',via(setting,'zoom','percent'),['0%','12.5%','100%','-1%'],['%','20px','1.2','x%']);
    for(const value of ['0','-1','125'])add(strict?311:[311,403],'bare '+value,setting(w('zoom',{percent:value})),!strict);
    if(!strict)for(const bad of ['1.2','px','1 2',''])add(403,'invalid unqualified '+bad,setting(w('zoom',{percent:bad})),false);
    scalar(319,'open string',via(setting,'documentType'),['','document','表单','值'.repeat(300)],[]);
    add(319,'documentType missing',setting(w('documentType')),false);
    scalar(371,'pixel measure',via(setting,'readModeInkLockDown','w',{actualPg:1,h:600,fontSz:'110%'}),uint,uintBad);

    const caps=slot('captions',setting),cap=w('caption',{name:'Axis'}),auto=w('autoCaption',{name:'Grid',caption:'Axis'});
    const autos=f=>caps(cap+inside('autoCaptions',f));
    attrs(19,autos,'autoCaption',{name:'Grid',caption:'Axis'});
    attrs(31,caps,'caption',{name:'Figure'}, {pos:'above',chapNum:1,heading:2,noLabel:0,numFmt:'decimal',sep:'period'},
      {pos:'x',chapNum:2,heading:'x',noLabel:2,numFmt:'x',sep:'x'});
    for(const n of [0,1,2,10]){
      add(20,'autoCaption '+n,autos(auto.repeat(n)),n!==0);
      add(32,'caption '+n,caps(cap.repeat(n)),n!==0);
    }
    add(32,'auto after',autos(auto));add(32,'auto before',caps(inside('autoCaptions',auto)+cap),false);
    add(32,'auto twice',caps(cap+inside('autoCaptions',auto).repeat(2)),false);
    add(20,'unexpected child',autos(w('caption')),false);
    enumeration(304,'CaptionPos',via(caps,'caption','pos',{name:'Figure'}));
  }
  if(suite==='forms'){
    const inRun=inner=>paragraph+inside('p',inside('r',inner));
    const fld=x=>inRun(w('fldChar',{fldCharType:'begin'},x));
    const model=slot('ffData',fld),input=slot('textInput',model),box=slot('checkBox',model),dd=slot('ddList',model);
    attrs(94,inRun,'fldChar',{fldCharType:'begin'},{fldLock:1,dirty:0},{fldCharType:'x',fldLock:4,dirty:5});
    enumeration(329,'FldCharType',via(inRun,'fldChar','fldCharType'));
    const fields={ffData:w('ffData'),fldData:inside('fldData','00'),numberingChange:w('numberingChange',{id:20,author:'Editor'})};
    for(const [key,xml] of Object.entries(fields)){
      add(94,key,fld(xml),!strict||key==='ffData');
      add(94,key+' repeat',fld(xml+xml),false);
      add(94,key+' followed by form',fld(xml+fields.ffData),false);
    }
    const branches={name:val('name','Station'),label:val('label',2),tabIndex:val('tabIndex',1),enabled:w('enabled'),
      calcOnExit:w('calcOnExit'),entryMacro:val('entryMacro','EntryLabel'),exitMacro:val('exitMacro','ExitLabel'),
      helpText:w('helpText'),statusText:w('statusText'),checkBox:inside('checkBox',w('sizeAuto')),ddList:w('ddList'),textInput:w('textInput')};
    add(87,'empty',model(''));add(87,'unexpected',model(w('unexpected')),false);
    add(87,'all',model(Object.values(branches).join('')));
    for(const [key,xml] of Object.entries(branches)){
      add(87,key,model(xml));add(87,key+' repeat',model(xml+xml));
    }
    const boxSize=val('size',18),auto=w('sizeAuto'),checked=w('checked'),initial=w('default');
    for(const [k,size] of [['explicit',boxSize],['auto',auto]]){
      for(const [label,children,ok] of [['only','',true],['default',initial,true],['checked',checked,true],
        ['both',initial+checked,true],['reversed',checked+initial,false],['repeat default',initial+initial,false],
        ['repeat checked',checked+checked,false],['second size',size,false]])add(85,k+' '+label,box(size+children),ok);
    }
    add(85,'empty',box(''),false);add(85,'mixed size',box(boxSize+auto),false);
    const ddHead=val('result',1),ddDefault=val('default',0),item=val('listEntry','Station');
    seq(86,dd,{result:ddHead,default:ddDefault});
    for(const n of [1,2,64])add(86,'entries '+n,dd(ddHead+ddDefault+item.repeat(n)));
    add(86,'entry before default',dd(item+ddDefault),false);
    seq(91,input,{type:val('type','regular'),default:val('default','X'),maxLength:val('maxLength',6),format:val('format','abc')});
    required(92,input,'type','date');enumeration(328,'FFTextType',via(input,'type'));
    for(const [id,st,tag,max] of [[88,325,'helpText',256],[89,326,'name',65],[90,327,'statusText',140],[139,351,'entryMacro',33],[139,351,'exitMacro',33]]){
      if(id===139)required(id,model,tag,'LocalLabel',null);
      else if(id===89)attrs(id,model,tag,{}, {val:'Field'},{val:'名'.repeat(max+1)});
      else{
        attrs(id,model,tag,{}, {val:'Field',type:'text'},{type:'x',val:'字'.repeat(max+1)});
        enumeration(343,'InfoTextType',via(model,tag,'type'));
      }
      scalar(st,tag,via(model,tag),['','X','文'.repeat(max-1),'A'.repeat(max)],['X'.repeat(max+1)]);
    }
    required(291,model,'tabIndex',0);add(291,'negative',model(val('tabIndex',-1)),false);
    const merge=slot('mailMerge',setting),main=val('mainDocumentType','formLetters'),dt=val('dataType','text');
    const present=x=>merge(main+dt+x);
    const odso=slot('odso',present),data=slot('fieldMapData',odso);
    const source=w('dataSource',{'r:id':'onlyXml'}),header=w('headerSource',{'r:id':'onlyXml'});
    const sequence=[main,w('linkToQuery'),dt,val('connectString','Inert'),val('query','Inert'),source,header,
      w('doNotSuppressBlankLines'),val('destination','newDocument'),val('addressFieldName','Office'),val('mailSubject','Local'),
      w('mailAsAttachment'),w('viewMergedData'),val('activeRecord',0),val('checkErrors',1),w('odso')];
    add(140,'minimum',merge(main+dt));add(140,'full',merge(sequence.join('')));add(140,'empty',merge(''),false);
    sequence.forEach((v,i)=>{
      add(140,'omitted '+i,merge(sequence.filter((_,j)=>i!==j).join('')),i!==0&&i!==2);
      add(140,'twice '+i,merge(sequence.map((x,j)=>j===i?x+x:x).join('')),false);
      if(i){const copy=sequence.slice();copy.splice(i-1,2,v,sequence[i-1]);add(140,'swapped '+i,merge(copy.join('')),false)}
    });
    for(const [id,st,type,host,tag,value] of [[141,352,'MailMergeDataType',x=>merge(main+x),'dataType','text'],
      [142,353,'MailMergeDest',present,'destination','newDocument'],[143,354,'MailMergeDocType',x=>merge(x+dt),'mainDocumentType','catalog'],
      [144,355,'MailMergeOdsoFMDFieldType',data,'type','dbColumn'],[145,356,'MailMergeSourceType',odso,'type','text']]){
      required(id,host,tag,value,id===141?null:'x');
      if(id===141){
        scalar(st,tag,via(host,tag),['','text','dBase','客户表','x'.repeat(260)],[]);
        add(st,'missing attribute',host(w(tag)),false);
      }else enumeration(st,type,via(host,tag));
    }
    seq(163,data,{type:val('type','dbColumn'),name:val('name','Label'),mappedName:val('mappedName','Title'),column:val('column',0),lid:val('lid','en-US'),dynamicAddress:w('dynamicAddress')});
    const cols=w('fieldMapData'),recipient=w('recipientData',{'r:id':'ref'});
    seq(162,odso,{udl:val('udl','Local'),table:val('table','List'),src:w('src',{'r:id':'ref'}),colDelim:val('colDelim',44),type:val('type','text'),fHdr:w('fHdr')});
    add(162,'repeated mapping and target',odso(w('fHdr')+cols.repeat(3)+recipient.repeat(3)));
    add(162,'wrong collection order',odso(recipient+cols),false);
    add(162,'late header',odso(cols+w('fHdr')),false);
    attrs(200,odso,'src',{'r:id':'relation'});
    add(200,'wrong id namespace',odso(w('src',{id:'relation'})),false);
  }
  if(suite==='parts'){
    const block=slot('docParts',rootPart('glossaryDocument'));
    const entry=slot('docPart',block),pr=slot('docPartPr',entry);
    const name=val('name','Mark'),content=inside('docPartBody',w('p'));
    const tagged=f=>pr(name+f);
    const behavior=slot('behaviors',tagged),type=slot('types',tagged);
    const category=x=>tagged(inside('category',x)),gallery=x=>category(name+x);
    const cat=inside('category',name+val('gallery','autoTxt'));
    const id=val('guid','{54404151-A461-4077-B45C-720AE805B27A}');
    const properties={name,style:val('style','Station'),category:cat,types:inside('types',val('type','normal')),
      behaviors:inside('behaviors',val('behavior','content')),description:val('description','Office'),guid:id};
    const all=Object.values(properties);
    seq(60,entry,{docPartPr:inside('docPartPr',name),docPartBody:content});
    required(61,behavior,'behavior','content');
    required(67,type,'type','normal');
    for(const [n,st,domain,host,tag,choice] of [[62,315,'DocPartBehavior',behavior,'behavior','content'],[68,317,'DocPartType',type,'type','normal']]){
      for(const i of [0,1,2,10])add(n,tag+' '+i,host(val(tag,choice).repeat(i)),i>0);
      add(n,tag+' unexpected',host(w('unexpected')),false);
      enumeration(st,domain,via(host,tag));
    }
    attrs(68,tagged,'types',{}, {all:1},{all:2},val('type','normal'));
    for(const [label,v,ok] of [['both',name+val('gallery','autoTxt'),true],['empty','',false],['name',name,false],
      ['gallery',val('gallery','autoTxt'),false],['swap',val('gallery','autoTxt')+name,false],['twice',(name+val('gallery','autoTxt')).repeat(2),false]]){
      add(63,label,category(v),ok);
    }
    required(64,gallery,'gallery','autoTxt');enumeration(316,'DocPartGallery',via(gallery,'gallery'));
    attrs(65,pr,'name',{val:'Mark'},{decorated:1},{decorated:3});
    attrs(115,tagged,'guid',{}, {val:'{54404151-A461-4077-B45C-720AE805B27A}'},{val:'AB'});
    add(66,'all',pr(all.join('')));add(66,'all reversed',pr([...all].reverse().join('')));
    all.forEach((v,i)=>{
      add(66,'omit '+i,pr(all.filter((_,j)=>i!==j).join('')),i!==0);
      add(66,'repeat '+i,pr(all.join('')+v),false);
    });
    const glossary=rootPart('glossaryDocument'),bg=w('background',{color:'auto'}),one=inside('docParts',inside('docPart',content));
    seq(114,glossary,{background:bg,docParts:one});
    for(const i of [0,1,2,12])add(69,'entry '+i,block(inside('docPart',content).repeat(i)),i>0);
    add(69,'wrong entry',block(w('p')),false);

    const frameSet=slot('frameset',web),frame=slot('frame',frameSet),bar=slot('framesetSplitbar',frameSet);
    const sized={sz:val('sz','50%'),framesetSplitbar:w('framesetSplitbar'),frameLayout:val('frameLayout','rows'),title:val('title','Pane')};
    seq(106,frameSet,sized);
    add(106,'nested frames',frameSet(Object.values(sized).join('')+w('frameset')+w('frame').repeat(3)+w('frameset')));
    add(106,'late title',frameSet(w('frame')+sized.title),false);
    seq(107,bar,{w:val('w','60'),color:val('color','002244'),noBorder:w('noBorder'),flatBorders:w('flatBorders')});
    const ref={'r:id':'rInfo'};
    seq(102,frame,{sz:val('sz','50%'),name:val('name','A'),title:val('title','B'),longDesc:w('longDesc',ref),
      sourceFileName:w('sourceFileName',ref),marW:val('marW',20),marH:val('marH',15),scrollbar:val('scrollbar','auto'),
      noResizeAllowed:w('noResizeAllowed'),linkedToFile:w('linkedToFile')});
    required(103,frameSet,'frameLayout','rows');required(105,frame,'scrollbar','auto');
    required(188,frame,'marW',20);required(188,frame,'marH',20);
    enumeration(331,'FrameLayout',via(frameSet,'frameLayout'));
    enumeration(332,'FrameScrollbar',via(frame,'scrollbar'));
    required(247,web,'targetScreenSz','1024x768');
    enumeration(387,'TargetScreenSz',via(web,'targetScreenSz'));
    attrs(165,web,'optimizeForBrowser',{}, {target:'W3C',val:1},{val:'x'});
    const margin=['marLeft','marRight','marTop','marBottom'].map(x=>val(x,120));
    const divs=slot('divs',web),div=x=>divs(w('div',{id:12},x)),m=margin.join('');
    const oneDiv=w('div',{id:14},m);
    attrs(55,divs,'div',{id:12},{},{id:'x'},m);
    margin.forEach((_,i)=>add(55,'omit margin '+i,div(margin.filter((_,j)=>i!==j).join('')),false));
    add(55,'full',div(w('blockQuote')+w('bodyDiv')+m+w('divBdr')+inside('divsChild',oneDiv).repeat(2)));
    seq(56,f=>div(m+inside('divBdr',f)),Object.fromEntries(['top','left','bottom','right'].map(k=>[k,val(k,'single')])));
    for(const i of [0,1,2,12]){
      add(57,'divs '+i,divs(oneDiv.repeat(i)),i>0);
      add(57,'divsChild '+i,div(m+inside('divsChild',oneDiv.repeat(i))),i>0);
    }
    add(57,'unexpected',divs(w('p')),false);
    seq(296,web,{frameset:w('frameset'),divs:inside('divs',oneDiv),encoding:val('encoding','utf-8'),optimizeForBrowser:w('optimizeForBrowser'),
      ...strict?{}:{relyOnVML:w('relyOnVML')},allowPNG:w('allowPNG'),doNotRelyOnCSS:w('doNotRelyOnCSS'),
      doNotSaveAsSingleFile:w('doNotSaveAsSingleFile'),doNotOrganizeInFolder:w('doNotOrganizeInFolder'),
      doNotUseLongFileNames:w('doNotUseLongFileNames'),pixelsPerInch:val('pixelsPerInch',120),
      targetScreenSz:val('targetScreenSz','1024x768'),saveSmartTagsAsXml:w('saveSmartTagsAsXml')});
    if(strict)add(296,'T only relyOnVML',web(w('relyOnVML')),false);

    const styles=rootPart('styles'),latent=slot('latentStyles',styles),lsd=w('lsdException',{name:'Sample'});
    attrs(130,styles,'latentStyles',{}, {defLockedState:0,defUIPriority:10,defSemiHidden:1,defUnhideWhenUsed:1,defQFormat:0,count:3},
      {defLockedState:2,defUIPriority:'x',defSemiHidden:3,defUnhideWhenUsed:3,defQFormat:3,count:'x'});
    attrs(136,latent,'lsdException',{name:'Sample'},{locked:0,uiPriority:10,semiHidden:1,unhideWhenUsed:1,qFormat:1},
      {locked:2,uiPriority:'x',semiHidden:2,unhideWhenUsed:2,qFormat:2});
    const style=f=>styles(w('style',{type:'paragraph',styleId:'Station'},f));
    const single={name:val('name','Station'),aliases:val('aliases','ST'),basedOn:val('basedOn','Normal'),next:val('next','Normal'),
      link:val('link','Body'),autoRedefine:w('autoRedefine'),hidden:w('hidden'),uiPriority:val('uiPriority',3),
      semiHidden:w('semiHidden'),unhideWhenUsed:w('unhideWhenUsed'),qFormat:w('qFormat'),locked:w('locked'),personal:w('personal'),
      personalCompose:w('personalCompose'),personalReply:w('personalReply'),rsid:val('rsid','00551100'),pPr:w('pPr'),
      rPr:w('rPr'),tblPr:w('tblPr'),trPr:w('trPr'),tcPr:w('tcPr')};
    seq(240,style,single);
    const tbl=w('tblStylePr',{type:'firstRow'});
    add(240,'conditional repeat',style(Object.values(single).join('')+tbl.repeat(2)));
    add(240,'conditional before properties',style(tbl+w('rPr')),false);
    attrs(240,styles,'style',{}, {type:'paragraph',styleId:'Station',default:1,customStyle:1},{type:'x',default:3,customStyle:3});
    enumeration(384,'StyleType',via(styles,'style','type',{styleId:'Station'}));
    seq(243,styles,{docDefaults:w('docDefaults'),latentStyles:w('latentStyles')});
    for(const n of [0,1,2,10]){
      add(130,'exceptions '+n,latent(lsd.repeat(n)));
      add(243,'styles '+n,styles(w('docDefaults')+w('latentStyles')+Array.from({length:n},(_,j)=>w('style',{styleId:'s'+j})).join('')));
    }
    add(130,'unexpected child',latent(w('p')),false);add(243,'style too early',styles(w('style')+w('latentStyles')),false);
  }
  if(suite==='controls'){
    const next=f=>paragraph+f,inline=slot('p',next);
    const span=inside('r',txt('Axis')),plain=inside('p',span),mark=w('bookmarkEnd',{id:88});
    const table=inside('tbl',w('tblPr')+w('tblGrid')+inside('tr',inside('tc',plain)));
    const sample={element:'station'},field=w('attr',{name:'tag',val:'A'});
    for(const [n,tag,host,value] of [[46,'customXml',next,plain],[50,'customXml',inline,span],[236,'smartTag',inline,span]]){
      const pr=tag==='customXml'?'customXmlPr':'smartTagPr',attr=f=>host(w(tag,sample,inside(pr,f)));
      const typed=inner=>host(w(tag,{element:'station'},inner));
      const id=pr==='customXmlPr'?48:235;
      attrs(n,host,tag,sample,{uri:'urn:local'},{element:'1 bad'},value);
      attrs(18,attr,'attr',{name:'tag',val:'A'},{uri:'urn:local'});
      for(const m of [0,1,3]){add(id,tag+' attr '+m,attr(field.repeat(m)));add(n,'token '+m,typed(value.repeat(m)))}
      add(id,'unexpected child',attr(w('bad')),false);
      add(n,'properties and content',typed(inside(pr,field)+value));
      add(n,'extra properties',typed(inside(pr,field).repeat(2)),false);
      add(n,'late properties',typed(value+w(pr)),false);
      if(id===48){
        const label=val('placeholder','Station');
        add(48,'placeholder and attrs',attr(label+field.repeat(2)));
        add(48,'late placeholder',attr(field+label),false);add(48,'multiple placeholder',attr(label+label),false);
      }
    }
    const block={p:plain,customXml:w('customXml',sample,plain),sdt:inside('sdt',inside('sdtContent',plain)),tbl:table,mark};
    const text={r:span,customXml:w('customXml',sample,span),smartTag:w('smartTag',sample,span),sdt:inside('sdt',inside('sdtContent',span)),
      dir:inside('dir',span),bdo:inside('bdo',span),fldSimple:w('fldSimple',{instr:' PAGE '},span),hyperlink:inside('hyperlink',span),
      subDoc:w('subDoc',{'r:id':'rel'}),mark};
    for(const [id,contentId,host,data] of [[208,211,next,block],[223,214,inline,text]]){
      const container=slot('sdt',host),content=slot('sdtContent',container);
      seq(id,container,{sdtPr:w('sdtPr'),sdtEndPr:w('sdtEndPr'),sdtContent:w('sdtContent')});
      add(contentId,'empty',content(''));
      for(const [name,fragment] of Object.entries(data)){
        add(contentId,name,content(fragment));add(contentId,name+' twice',content(fragment.repeat(2)));
      }
      add(contentId,'unknown',content(w('extra')),false);
    }
    const ed=slot('sdtEndPr',slot('sdt',inline)),pr=slot('sdtPr',slot('sdt',inline));
    for(const i of [0,1,2,6])add(219,'end properties '+i,ed(inside('rPr',w('b')).repeat(i)));
    add(219,'invalid end',ed(w('r')),false);
    const key={xpath:'/root/item',storeItemID:'{45444140-1111-4F22-8A33-556677889900}'};
    const alias=val('docPart','Station');
    const ordered={rPr:w('rPr'),alias:val('alias','Tag'),tag:val('tag','Marker'),id:val('id',5),
      lock:val('lock','unlocked'),placeholder:inside('placeholder',alias),temporary:w('temporary'),showingPlcHdr:w('showingPlcHdr'),
      dataBinding:w('dataBinding',key),label:val('label',1),tabIndex:val('tabIndex',2)};
    seq(221,pr,ordered);
    const types=['equation','comboBox','date','docPartObj','docPartList','dropDownList','picture','richText','text','citation','group','bibliography'];
    for(const t of types){
      add(221,t,pr(w(t)));
      add(221,t+' repeated',pr(w(t).repeat(2)),false);
      add(221,t+' followed by text',pr(w(t)+w('text')),false);
      add(221,t+' after properties',pr(Object.values(ordered).join('')+w(t)));
    }
    add(221,'type before options',pr(w('text')+ordered.alias),false);
    attrs(51,pr,'dataBinding',key,{prefixMappings:"xmlns:p='urn:test'"});
    attrs(134,pr,'lock',{}, {val:'unlocked'},{val:'x'});
    enumeration(349,'Lock',via(pr,'lock'));
    const place=slot('placeholder',pr);
    for(const i of [0,1,2])add(189,'placeholder '+i,place(alias.repeat(i)),i===1);
    add(189,'placeholder unexpected',place(w('text')),false);
    for(const [id,tag] of [[210,'comboBox'],[218,'dropDownList']]){
      const list=slot(tag,pr),item=w('listItem',{displayText:'Show',value:'entry'});
      for(const i of [0,1,2,5])add(id,'list '+i,list(item.repeat(i)));
      attrs(id,pr,tag,{}, {lastValue:'entry'},{},item);
      add(id,'invalid list',list(w('text')),false);
      attrs(220,list,'listItem',{}, {displayText:'Show',value:'entry'});
    }
    const date=slot('date',pr),stamp='2028-02-29T12:11:00+08:00';
    attrs(215,pr,'date',{}, {fullDate:stamp},{fullDate:'2025-02-29'});
    seq(215,date,{dateFormat:val('dateFormat','yyyy-MM-dd'),lid:val('lid','zh-CN'),store:val('storeMappedDataAs','date'),calendar:val('calendar','gregorian')});
    attrs(216,date,'storeMappedDataAs',{}, {val:'text'},{val:'x'});
    attrs(30,date,'calendar',{}, {val:'gregorian'},{val:'invalid'});
    enumeration(377,'SdtDateMappingType',via(date,'storeMappedDataAs'));
    scalar(309,'dateTime',via(pr,'date','fullDate'),[stamp,'2000-02-29T00:00:00Z','2026-12-01T23:59:59.123','2024-01-01T00:00:00-14:00'],
      ['2001-02-29T12:00:00Z','2025-01-01','2024-01-01T24:59:60','2026-12-01T13:00:00+14:01']);
    for(const tag of ['docPartObj','docPartList'])seq(217,slot(tag,pr),{gallery:val('docPartGallery','A'),category:val('docPartCategory','B'),unique:w('docPartUnique')});
    attrs(224,pr,'text',{}, {multiLine:1},{multiLine:2});
  }
  if(suite==='stories'){
    const table=inside('tbl',w('tblPr')+w('tblGrid')+inside('tr',inside('tc',w('p'))));
    const variants=[w('p'),table,inside('sdt',inside('sdtContent',w('p'))),
      w('customXml',{element:'body'},w('p')),w('bookmarkEnd',{id:3}),w('altChunk')];
    const blocks=(id,host)=>{
      for(const xml of variants)add(id,'block '+xml.slice(0,22),host(xml));
      add(id,'mixed blocks',host(variants.join('')+w('p')));
      add(id,'bare text run',host(token),false);
    };
    const body=inside('body',paragraph),bg=w('background'),root=rootPart('document');
    const malformed=(id,label,inner,refuse,ok=false)=>add(id,label,{...root(inner),refuse},ok);
    malformed(75,'schema optional, session requires body','','docx-invalid-body',true);
    malformed(75,'duplicate body',body+body,'docx-invalid-body');
    malformed(24,'body two sectPr',inside('body',paragraph+w('sectPr')+w('sectPr')),'docx-invalid-final-section');
    malformed(24,'body reversed',inside('body',w('sectPr')+paragraph),'docx-invalid-final-section');
    add([75,24],'empty body',{...doc(''),insert:true});
    for(const value of ['strict','transitional','bogus'])
      add(75,'conformance '+value,{...doc(paragraph),attrs:' w:conformance="'+value+'"'},value!=='bogus');
    add([75,76],'body only',root(body));
    add([75,76],'background then body',root(bg+body));
    add([75,76],'duplicate background',root(bg+bg+body),false);
    add([75,76],'reversed',root(body+bg),false);
    const back=xml=>root(xml+body);
    attrs(21,back,'background',{}, {color:'123ABC',themeColor:'accent1',themeTint:'a0',themeShade:'fe'},
      {color:'1',themeColor:'red',themeTint:'1',themeShade:'ff1'});
    add(21,'auto',back(w('background',{color:'auto'})));
    add(21,'one drawing',back(inside('background',w('drawing'))));
    add(21,'two drawings',back(inside('background',w('drawing').repeat(2))),false);
    add(21,'foreign',back(inside('background','<x xmlns="urn:unexpected"/>')),false);
    for(const ns of ['urn:schemas-microsoft-com:vml','urn:schemas-microsoft-com:office:office'])
      add(21,ns,back(inside('background','<x xmlns="'+ns+'"/>')),!strict);
    for(const tag of ['body','docPartBody']){
      const host=tag==='body'?xml=>paragraph+xml:slot('docPartBody',slot('docPart',slot('docParts',rootPart('glossaryDocument'))));
      blocks(24,host);
      add(24,tag+' final section',host(w('sectPr')));
      if(tag!=='body'){
        add(24,tag+' empty',host(''));
        add(24,tag+' reversed',host(w('sectPr')+w('p')),false);
        add(24,tag+' duplicate',host(w('sectPr').repeat(2)),false);
      }
    }
    for(const tag of ['hdr','ftr']){
      blocks(117,rootPart(tag));
      add(117,tag+' empty',rootPart(tag)(''));
    }
    for(const [id,tag] of [[84,'endnote'],[101,'footnote'],[42,'comment']]){
      const host=rootPart(tag+'s'),comment=tag==='comment',attr=comment?{author:'Q'}:{};
      const item=index=>w(tag,{id:index,...attr},w('p'));
      add(id,tag+' list empty',host(''));
      add(id,tag+' singleton',host(item(18)));
      add(id,tag+' siblings',host(item(18)+item(19)));
      add(id,tag+' wrong element',host(w('p')),false);
      blocks(comment?41:109,xml=>host(w(tag,{id:18,...attr},xml)));
      if(comment)attrs(41,host,tag,{id:18,author:'Q'},{initials:'Q',date:'2026-12-13T00:00:00Z'},{id:'x',date:'abc'});
      else{
        attrs(109,host,tag,{id:18},{type:'normal'},{id:'bad',type:'foo'});
        enumeration(333,'FtnEdn',via(host,tag,'type',{id:18}));
      }
    }
    const recipients=rootPart('recipients'),record=slot('recipientData',recipients);
    const field=val('column',0),key=val('uniqueTag','UDE='),item=inside('recipientData',field+key);
    add(199,'empty',recipients(''),false);
    add(199,'one record',recipients(item));
    add(199,'two records',recipients(item+inside('recipientData',field+val('uniqueTag','UDM='))));
    add(199,'unexpected child',recipients(w('bad')),false);
    for(const x of ['',w('active'),val('active','true')])add(198,'active '+x,record(x+field+key));
    for(const x of ['',field,key,key+field,field+field+key,field+key+key,field+w('active')+key,w('active').repeat(2)+field+key])
      add(198,'incomplete or reversed '+x,record(x),false);
    attrs(22,xml=>record(field+xml),'uniqueTag',{val:'UDE='},{},{val:'!'});
    scalar(22,'base64',v=>record(field+val('uniqueTag',v)),['','   ','UDE=','U D E =','AA==','AQID','QQ==','////',' A   A = = ','A&#9;A&#13;= =','AQID Zg=='],
      ['UDE','*','@===','AB==','ABC=','QQ==AAAA','AA=','QQ===','__-_']);
  }
  if(suite==='declarations'){
    // Synthetic, inactive settings only. Data values are inert one-byte
    // markers, not credentials. No locked document, no password operation.
    const modern={algorithmName:'test',hashValue:'QQ==',saltValue:'Qg==',spinCount:'0'};
    const old={cryptProviderType:'custom',cryptAlgorithmClass:'custom',cryptAlgorithmType:'custom',
      cryptAlgorithmSid:1,cryptSpinCount:0,cryptProvider:'test',algIdExt:'00000001',algIdExtSource:'test',
      cryptProviderTypeExt:'00000002',cryptProviderTypeExtSource:'test',hash:'Qw==',salt:'RA=='};
    for(const [id,tag] of [[70,'documentProtection'],[297,'writeProtection']]){
      const document=tag==='documentProtection';
      const basic=document?{edit:'none',formatting:0,enforcement:0}:{recommended:0};
      const bad=document?{edit:'?',formatting:'?',enforcement:'?'}:{recommended:'?'};
      attrs(id,setting,tag,{},basic,bad);
      attrs([id,434],setting,tag,{},modern,{hashValue:'***',saltValue:'***',spinCount:'?'});
      if(strict){
        for(const [name,value] of Object.entries(old))add(id,tag+' T-only '+name,setting(w(tag,{[name]:value})),false);
      }else{
        attrs([id,436],setting,tag,{},old,{cryptProviderType:'?',cryptAlgorithmClass:'?',cryptAlgorithmType:'?',
          cryptAlgorithmSid:'?',cryptSpinCount:'?',algIdExt:'1234',cryptProviderTypeExt:'?',hash:'***',salt:'***'});
        add([id,434,436],tag+' both groups',setting(w(tag,{...modern,...old,...basic})));
      }
    }
    enumeration(318,'DocProtect',via(setting,'documentProtection','edit',{enforcement:0}));
    for(const tag of ['hdrShapeDefaults','shapeDefaults']){
      const child='<o:probe xmlns:o="urn:schemas-microsoft-com:office:office"/>';
      for(const count of [0,1,3])add(230,tag+' count '+count,setting(inside(tag,child.repeat(count))),!strict);
      add(230,tag+' wrong namespace',setting(inside(tag,'<x:probe xmlns:x="urn:test"/>')),false);
      add(230,tag+' unexpected attribute',setting(w(tag,{bad:1})),false);
    }
  }
  if(suite==='objects'){
    const section=xml=>paragraph+xml;
    const rel={'r:id':'item'},chunk=slot('altChunk',section);
    attrs(16,section,'altChunk',{},rel);
    seq(16,chunk,{altChunkPr:w('altChunkPr')});
    seq(17,slot('altChunkPr',chunk),{matchSrc:w('matchSrc')});
    for(const value of ['true','false','invalid'])
      add(17,'match source '+value,chunk(inside('altChunkPr',val('matchSrc',value))),value!=='invalid');
    const host=slot('object',run),pict=slot('pict',run);
    attrs(45,host,'control',{}, {name:'demo',shapeid:'shape1',...rel});
    if(!strict)attrs(45,pict,'control',{}, {name:'demo',shapeid:'shape1',...rel});
    const data={drawAspect:'icon',progId:'demo',shapeId:'shape1',fieldCodes:'label'};
    const link={...rel,updateMode:'always'};
    attrs(160,host,'objectEmbed',rel,data,{drawAspect:'?'});
    attrs(161,host,'objectLink',link,{...data,lockedField:0},{drawAspect:'?',updateMode:'?',lockedField:'?'});
    for(const [name,base] of [['objectEmbed',rel],['objectLink',link]])enumeration(361,'ObjectDrawAspect',via(host,name,'drawAspect',base));
    enumeration(362,'ObjectUpdateMode',via(host,'objectLink','updateMode',rel));
    attrs(159,run,'object',{}, {dxaOrig:100,dyaOrig:100},{dxaOrig:-1,dyaOrig:'?'});
    const vml='<v:shape xmlns:v="urn:schemas-microsoft-com:vml"/>',office='<o:probe xmlns:o="urn:schemas-microsoft-com:office:office"/>';
    const movie=w('movie',rel),ctl=w('control'),draw=w('drawing');
    for(const choice of [ctl,w('objectEmbed',rel),w('objectLink',link),movie]){
      add(159,'single '+choice,host(choice));
      add(159,'drawing then '+choice,host(draw+choice));
      add(159,'reverse '+choice,host(choice+draw),false);
      add(159,'duplicate '+choice,host(choice+choice),false);
      add(159,'two choices '+choice,host(choice+(choice===ctl?movie:ctl)),false);
    }
    add(159,'duplicate drawing',host(draw+draw),false);
    add(159,'foreign',host(w('bad')),false);
    for(const xml of [vml,office,vml+office+vml])add(159,'legacy '+xml,host(xml+ctl),!strict);
    for(const xml of ['',vml,office,ctl,movie,movie+ctl,vml+movie+ctl,office+vml+office])add(186,'picture '+xml,pict(xml),!strict,!strict&&!xml.includes(office));
    for(const xml of [ctl+movie,ctl+ctl,movie+movie,w('bad'),ctl+vml])add(186,'invalid picture '+xml,pict(xml),false);
    add(186,'office lock',pict('<o:lock xmlns:o="urn:schemas-microsoft-com:office:office"/>'),!strict,false);
    const math=strict?'http://purl.oclc.org/ooxml/officeDocument/math':'http://schemas.openxmlformats.org/officeDocument/2006/math';
    const equation=xml=>para('<m:oMath xmlns:m="'+math+'">'+xml+'</m:oMath>');
    const fields=[w('customXml',{element:'axis'}),w('fldSimple',{instr:' PAGE '}),w('hyperlink')];
    for(const field of fields){
      add(422,'one '+field,equation(field));
      add(422,'repeat '+field,equation(field.repeat(2)));
    }
    add(422,'empty',equation(''));
    add(422,'ordered',equation(fields.join('')));
    add(422,'reversed',equation(fields.reverse().join('')));
    add(422,'invalid paragraph',equation(w('p')),false);
    const ns=strict?'http://purl.oclc.org/ooxml/drawingml/':'http://schemas.openxmlformats.org/drawingml/2006/';
    const frame=(anchor,content='',index=1)=>{
      const tag=anchor?'anchor':'inline';
      const attributes=anchor?' relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1" simplePos="0"':'';
      const pos=anchor?'<wp:simplePos x="0" y="0"/>'+['H','V'].map(axis=>'<wp:position'+axis+' relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:position'+axis+'>').join(''):'';
      return '<wp:'+tag+' xmlns:wp="'+ns+'wordprocessingDrawing"'+attributes+'>'+pos+
        '<wp:extent cx="14400" cy="14400"/>'+(anchor?'<wp:wrapNone/>':'')+'<wp:docPr id="'+index+'" name="Box"/>'+
        '<a:graphic xmlns:a="'+ns+'main"><a:graphicData uri="urn:example">'+content+'</a:graphicData></a:graphic></wp:'+tag+'>';
    };
    const drawing=slot('drawing',run);
    add(77,'empty choice',drawing(''));
    for(const anchor of [false,true]){
      const name=anchor?'anchor':'inline';
      add(77,name,drawing(frame(anchor)));
      add(77,'two '+name,drawing(frame(anchor)+frame(anchor,'',2)));
      add(77,'mixed '+name,drawing(frame(anchor)+frame(!anchor,'',2)));
      add(77,'missing children '+name,drawing('<wp:'+name+' xmlns:wp="'+ns+'wordprocessingDrawing"/>'),false);
    }
    add(77,'unexpected',drawing(w('bad')),false);
    // This named type has no concrete element declaration. Instantiate it
    // using xsi:type under the extension list of wp:docPr.
    const range=attrs=>drawing(frame(false).replace('name="Box"/>','name="Box"><a:extLst xmlns:a="'+ns+
      'main"><a:ext uri="urn:example"><q:range xmlns:q="urn:example" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance" '+
      'xsi:type="w:CT_TrackChangeRange" '+Object.entries(attrs).map(([key,value])=>'w:'+key+'="'+value+'"').join(' ')+'/></a:ext></a:extLst></wp:docPr>'));
    const base={id:1,author:'Tester'};
    add(286,'omitted',range(base));
    for(const v of ['prev','next','other'])add(286,v,range({...base,displacedByCustomXml:v}),v!=='other');
    for(const x of [{author:'Tester'},{id:1},{...base,id:'x'},{...base,bad:1}])add(286,JSON.stringify(x),range(x),false);
  }
  if(suite==='options'){
    // Enumerate the actual sibling sequence independently for both families.
    const path=packageFile('document/assets/ooxml-schemas/OfficeOpenXML-XMLSchema-')+
      (strict?'Strict':'Transitional')+'.zip';
    const xsd=strFromU8(unzipSync(readFileSync(path))['wml.xsd']);
    const declaration=xsd.split('<xsd:complexType name="CT_Settings">')[1].split('</xsd:complexType>')[0];
    const ns=name=>xsd.split('xmlns:'+name+'="')[1].split('"')[0];
    const sample={
      'm:mathPr':'<m:mathPr xmlns:m="'+ns('m')+'"/>',
      'sl:schemaLibrary':'<sl:schemaLibrary xmlns:sl="'+ns('sl')+'"/>',
      trackRevisions:val('trackRevisions',0),
      zoom:w('zoom',{percent:'80%'}),view:val('view','print'),
      activeWritingStyle:w('activeWritingStyle',{lang:'en-US',vendorID:'local',dllVersion:1,checkStyle:1,appName:'Local'}),
      attachedTemplate:w('attachedTemplate',{'r:id':'blank'}),
      stylePaneSortMethod:val('stylePaneSortMethod','name'),documentType:val('documentType','letter'),
      mailMerge:inside('mailMerge',val('mainDocumentType','formLetters')+val('dataType','text')),
      summaryLength:val('summaryLength','70%'),
      characterSpacingControl:val('characterSpacingControl','doNotCompress'),
      captions:inside('captions',w('caption',{name:'Sample'})),
      readModeInkLockDown:w('readModeInkLockDown',{actualPg:1,w:512,h:640,fontSz:'100%'}),
    };
    const slots=[...declaration.matchAll(/<xsd:element ([^>]+)>/gu)].map(([,a])=>{
      const name=a.match(/(?:name|ref)="([^"]+)"/u)[1];
      const xml=sample[name]??(/CT_(?:DecimalNumber|TwipsMeasure|String)"/u.test(a)?val(name,80):
        a.includes('CT_Kinsoku')?w(name,{lang:'en-US',val:'.'}):w(name));
      return {name,xml,repeat:a.includes('maxOccurs="unbounded"')};
    });
    assert.equal(slots.length,strict?96:98);
    const test=(label,xml,ok=true)=>add(229,label,{...setting(xml),containsTrack:xml.includes('<w:trackRevisions')},ok);
    test('empty','');
    test('full sequence',slots.map(x=>x.xml).join(''));
    test('unexpected',w('bad'),false);
    for(const [i,{name,xml,repeat}] of slots.entries()){
      test(name+' alone',xml);
      test(name+' twice',xml+xml,repeat);
      if(i)test(name+' reversed',xml+slots[i-1].xml,false);
    }
  }
  if(suite==='boxes'){
    const table=inside('tbl',w('tblPr')+w('tblGrid')+inside('tr',inside('tc',w('p'))));
    const vml=child=>run(inside('pict','<v:shape id="box-sample" xmlns:v="urn:schemas-microsoft-com:vml"><v:textbox>'+child+'</v:textbox></v:shape>'));
    const box=slot('txbxContent',vml),p=w('p');
    for(const [label,body] of Object.entries({empty:'',paragraph:p,paragraphs:p+p,table,tables:table+table,
      before:p+table,after:table+p,mixed:p+table+p+table,block:inside('sdt',inside('sdtContent',p))})){
      add(289,label,box(body),!strict);
    }
    const wrong='http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
    // With the VML schema in scope, qualified foreign children must
    // fail the ##local alternative. Also verify transactional refusal.
    const content=paragraph.replace('North','Green');
    for(const [tag,child] of [['wrong namespace','<wp:txbxContent xmlns:wp="'+wrong+'">'+content+'</wp:txbxContent>'],
      ['local content','<local>'+content+'</local>'],['Word','<w:txbxContent>'+content+'</w:txbxContent>']]){
      add(289,tag,{...doc(vml(child)),hostCheck:!strict&&tag},!strict&&tag!=='wrong namespace');
    }
    add(289,'unexpected run',box(token),false);
    add(289,'unexpected section',box(w('sectPr')),false);
  }
  return rows;
}

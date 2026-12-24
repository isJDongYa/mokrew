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

export const tag=(name,attrs='',body='')=>'<a:'+name+attrs+(body?'>'+body+'</a:'+name+'>':'/>');
export const attr=(name,value)=>value===undefined?'':' '+name+'="'+value+'"';
export const update=(key,expected,value,more={})=>({key,expected,value,...more});
export const code=n=>'DG-'+String(n).padStart(3,'0');
const bodyRoot='chartSpace.chart[0].title[0].tx[0].rich[0]';
const body=bodyRoot+'.bodyPr[0]',para=bodyRoot+'.p[0]',pp=para+'.pPr[0]',rp=para+'.r[0].rPr[0]';
const word=tag('t','','Gate');
const run=tag('r','',word);
const paragraph=(content=run)=>tag('p','',content);
const props=(attrs='',children='')=>tag('bodyPr',attrs,children);
const list=(content='')=>tag('lstStyle','',content);
const textBody=(attr='',elements='')=>props(attr,elements)+paragraph();
const textRuns=content=>props()+paragraph(content);
const textPara=(attrs='',nodes='')=>textRuns(tag('pPr',attrs,nodes)+run);
const textFmt=(attrs='',nodes='')=>textRuns(tag('r','',tag('rPr',attrs,nodes)+word));
const value=v=>attr('val',v);
export function suite({values,xml},wrap){
  const cases=[];
  const add=(ids,name,body,extra={})=>cases.push({ids:ids.map(code),name,xml:wrap(body),...extra});
  const bad=(ids,name,body,error,extra={})=>add(ids,name,body,{error,...extra});
  const edit=(ids,name,body,after,changes,extra={})=>add(ids,name,body,{changes,expected:wrap(after),...extra});
  const change=(ids,name,key,from,to,make,extra={})=>edit(ids,name,make(from),make(to),[update(key,from,to)],extra);
  function cycle(ids,stem,key,make,positive,error,settings={}){
    const {initial,invalid=['unknown'],unit,asset,required,guards}=settings;
    const valuesList=typeof positive==='string'?values(positive):positive;
    function direct(before,next,label){
      const from=before??initial;
      const info={defaulted:before===undefined};
      if(unit){
        info.unit=typeof unit==='string'?unit:unit(from);
        info.afterUnit=typeof unit==='string'?unit:unit(next);
      }
      edit(ids,stem+'-'+label,make(before),make(next),[update(key,from,next,info)],{asset,...(label===0&&guards?{guards}:{})});
    }
    valuesList.forEach((v,i)=>direct(v,valuesList[(i+1)%valuesList.length],i));
    if(initial!==undefined)direct(undefined,valuesList.find(v=>v!==initial),'default');
    if(required)bad(ids,stem+'-missing',make(undefined),error,{asset});
    invalid.forEach((v,i)=>bad(ids,stem+'-bad'+i,make(v),error,{asset,raw:v}));
  }
  return {cases,add,bad,change,cycle,edit};
}
export function drawingTextCases(options){
  const {xml,family}=options;
  const rich=xml.match(/<c:rich>.*?<\/c:rich>/su)[0];
  const wrap=body=>xml.replace(rich,()=>'<c:rich>'+body+'</c:rich>');
  const {cases,add,bad,change,cycle,edit}=suite(options,wrap);
  const strict=family==='strict';
  assert.ok(rich.includes('sz="1900"'));
  change([288,302,323,335,353,354],'original-size',rp+'@sz','1900','2200',
    value=>rich.slice('<c:rich>'.length,-'</c:rich>'.length).replace('sz="1900"','sz="'+value+'"'));
  for(const [id,name,stem,type]of [
    [289,'anchor','anchor','TextAnchoringType'],[290,'vertOverflow','vert-overflow','TextVertOverflowType'],
    [291,'horzOverflow','horz-overflow','TextHorzOverflowType'],[292,'vert','vertical','TextVerticalType'],
    [293,'wrap','angle-wrap','TextWrappingType'],
  ])cycle([id,301,302],stem,body+'@'+name,v=>textBody(attr(name,v)),type,'bodyPr',{guards:['other']});
  cycle([294,301],'columns',body+'@numCol',v=>textBody(attr('numCol',v)),['1','16'],'bodyPr',{invalid:['0','17','1.25']});
  cycle([301],'upright',body+'@upright',v=>textBody(attr('upright',v)),['false','true'],'bodyPr',{initial:'false'});
  cycle([27,28,301],'inset-emu',body+'@lIns',v=>textBody(attr('lIns',v)),['-2147483648','0','2147483647'],'bodyPr',
    {unit:'emu',invalid:['-2147483649','2147483648']});
  cycle([27,301],'inset-measure',body+'@lIns',v=>textBody(attr('lIns',v)),['-1.25pt','2mm','1.5in','3cm','4pc','6pi'],'bodyPr',
    {unit:v=>v.slice(-2),invalid:['1em','2.5','12%']});
  cycle([30,301],'column-spaces',body+'@spcCol',v=>textBody(attr('spcCol',v)),['0','2147483647'],'bodyPr',
    {unit:'emu',invalid:['-1','2147483648','2mm']});
  cycle([31,301],'text-angle',body+'@rot',v=>textBody(attr('rot',v)),['-2147483648','0','2147483647'],'bodyPr',
    {unit:'degree/60000',invalid:['-2147483649','2147483648','15.5']});
  if (!strict) for(const test of cases) {
    // Both families in 2016 permit rot. Transitional 2026 removed it.
    if (test.name.startsWith('text-angle-')&&test.changes)test.oldOnly='bodyPr';
  }
  const warp=v=>textBody('',tag('prstTxWarp',attr('prst',v),tag('avLst')));
  cycle([198,223,301],'warp',body+'.prstTxWarp[0]@prst',warp,'TextShapeType','prstTxWarp',{required:true});
  bad([223],'warp-extra',textBody('',tag('prstTxWarp',' prst="textPlain"',tag('avLst')+tag('avLst'))),'avLst');
  bad([301],'body-order',textBody('',tag('spAutoFit')+tag('prstTxWarp',' prst="textPlain"')),'prstTxWarp');
  bad([302],'no-body-pr',paragraph(),'p');
  bad([302],'no-paragraph',props()+list(),'rich');
  const autofit=(k,v)=>textBody('',tag('normAutofit',attr(k,v)));
  const fit=body+'.normAutofit[0]@';
  cycle([296,297,300],'font-scale',fit+'fontScale',v=>autofit('fontScale',v),['1%','80.5%','100%'],'normAutofit',
    {initial:'100%',unit:'percent',invalid:strict?['1000','10.5','a%']:['999','100001','10.5','a%']});
  cycle([297,338],'reduce',fit+'lnSpcReduction',v=>autofit('lnSpcReduction',v),['0%','3.75%','100%'],'normAutofit',
    {initial:'0%',unit:'percent',invalid:strict?['0','2.5']:['-1','13200001']});
  if(!strict)cycle([296,297,359],'scale-integer',fit+'fontScale',v=>autofit('fontScale',v),['1000','35000','100000'],'normAutofit',
    {unit:'thousandth-percent',invalid:['999','100001','1.5']});
  const mode=(ids,name,key,make,from,to,next,afterKey,after)=>edit(ids,name,make(tag(from)),make(next),[
    update(key+'.'+from+'[0]@mode',from,to,{afterKey:key+'.'+to+'[0]@'+afterKey,after}),
  ],{guards:['invalid']});
  mode([298,300],'shape-autofit',body,v=>textBody('',v),'spAutoFit','noAutofit',tag('noAutofit'),'mode','noAutofit');
  mode([299,300],'no-autofit',body,v=>textBody('',v),'noAutofit','spAutoFit',tag('spAutoFit'),'mode','spAutoFit');
  for(const [id,name]of [[298,'spAutoFit'],[299,'noAutofit']])
    bad([id],name+'-child',textBody('',tag(name,'',tag('r'))),name);
  bad([300],'fit-choice',textBody('',tag('normAutofit')+tag('noAutofit')),'noAutofit');
  const flat=v=>textBody('',tag('flatTx',attr('z',v)));
  cycle([25,26,136,137],'text-depth',body+'.flatTx[0]@z',flat,['-27273042329600','27273042316900'],'flatTx',
    {unit:'emu',initial:'0',invalid:['-27273042329601','27273042316901','2.25']});
  cycle([25,136],'text-depth-units',body+'.flatTx[0]@z',flat,['2pt','-2.3pc','1mm','2pi','2.5cm','4in'],'flatTx',
    {unit:v=>v.slice(-2),invalid:['4px','3cm3']});
  change([137],'text-sp3d',body+'.sp3d[0]@z','0','76200',v=>textBody('',tag('sp3d',attr('z',v))));
  bad([137],'text-3d-choice',textBody('',tag('sp3d')+tag('flatTx')),'flatTx');
  for(const [id,name,stem,kind]of [[348,'algn','align','TextAlignType'],[349,'fontAlgn','font-align','TextFontAlignType']])
    cycle([id,351,288],stem,pp+'@'+name,v=>textPara(attr(name,v)),kind,'pPr');
  for(const [id,key,lo,hi,unit]of [[341,'marL',0,51206400,'emu'],[341,'marR',0,51206400,'emu'],
    [342,'indent',-51206400,51206400,'emu'],[350,'lvl',0,8,undefined]]){
    cycle([id,351],key,pp+'@'+key,v=>textPara(attr(key,v)),[String(lo),String(hi)],'pPr',
      {unit,invalid:[String(lo-1),String(hi+1),'1.5']});
  }
  const levels=['defPPr',...Array.from({length:9},(_,i)=>'lvl'+(i+1)+'pPr')];
  for(const key of levels){
    const listStyle=v=>props()+list(levels.map(k=>tag(k,attr('algn',k===key?v:'ctr'))).join('')+tag('extLst'))+paragraph();
    change([295,351],'list-'+key,bodyRoot+'.lstStyle[0].'+key+'[0]@algn','l','r',listStyle);
  }
  add([295],'list-empty',props()+list()+paragraph());
  bad([295],'list-order',props()+list(tag('lvl2pPr')+tag('lvl1pPr'))+paragraph(),'lvl1pPr');
  bad([288],'props-late',textRuns(run+tag('pPr')),'pPr');
  bad([351],'space-late',textPara('',tag('spcAft','',tag('spcPts',value(150)))+tag('buNone')+tag('lnSpc')),'lnSpc');
  add([288],'empty-paragraph',props()+paragraph(''));
  const bullets=nodes=>textPara('',nodes);
  const character=nodes=>textFmt('',nodes);
  mode([305,306],'follow-bullet-color',pp,bullets,'buClrTx','buClr',tag('buClr','',tag('schemeClr',value('tx1'))),'ignored','tx1');
  cases.at(-1).changes[0].afterKey=pp+'.buClr[0].schemeClr[0]@val';
  mode([309,312],'follow-bullet-size',pp,bullets,'buSzTx','buSzPct',tag('buSzPct',value('100%')),'val','100%');
  mode([313,314],'follow-bullet-typeface',pp,bullets,'buFontTx','buFont',tag('buFont',attr('typeface','+mn-lt')),'typeface','+mn-lt');
  mode([318,319],'bullet-off',pp,bullets,'buNone','buChar',tag('buChar',attr('char','•')),'char','•');
  mode([328,331],'follow-underline',rp,character,'uLnTx','uLn',tag('uLn'),'ignored','');
  const stroke=cases.at(-1);
  stroke.changes[0].removed=true;
  mode([329,332],'follow-fill',rp,character,'uFillTx','uFill',tag('uFill','',tag('noFill')),'ignored','noFill');
  cases.at(-1).changes[0].afterKey=rp+'.uFill[0].noFill[0]@mode';
  for(const [name,id]of [['buClrTx',305],['buSzTx',309],['buFontTx',313],['buNone',318],['uLnTx',328],['uFillTx',329]]){
    const make=name.startsWith('bu')?bullets:character;
    bad([id],name+'-nested',make(tag(name,'',tag('r'))),name);
  }
  const explicit=val=>tag('solidFill','',tag('srgbClr',value(val)));
  const colored=v=>bullets(tag('buClr','',tag('srgbClr',value(v))));
  change([306],'bullet-color',pp+'.buClr[0].srgbClr[0]@val','248063','862149',colored);
  const under=v=>character(tag('uFill','',explicit(v)));
  change([330,332],'underline-fill',rp+'.uFill[0].solidFill[0].srgbClr[0]@val','1746AF','2358A7',under);
  change([331],'underline-width',rp+'.uLn[0]@w','12700','38100',v=>character(tag('uLn',attr('w',v))));
  bad([330],'underline-fill-missing',character(tag('uFill')),'uFill');
  bad([331],'underline-choice',character(tag('uLnTx')+tag('uLn')),'uLn');
  bad([332],'underline-paint-choice',character(tag('uFillTx')+tag('uFill','',tag('noFill'))),'uFill');
  bad([306],'bullet-color-choice',bullets(tag('buClrTx')+tag('buClr','',tag('srgbClr',value('1248AC')))),'buClr');
  bad([312],'bullet-size-choice',bullets(tag('buSzTx')+tag('buSzPct',value('64%'))),'buSzPct');
  bad([314],'bullet-face-choice',bullets(tag('buFontTx')+tag('buFont',attr('typeface','Run'))),'buFont');
  bad([319],'bullet-choice',bullets(tag('buNone')+tag('buChar',attr('char','*'))),'buChar');
  const pctBullet=v=>bullets(tag('buSzPct',value(v)));
  const pctAddress=pp+'.buSzPct[0]@val';
  cycle([307,308,310,312],'bullet-percent',pctAddress,pctBullet,['25%','099%','400%'],'buSzPct',
    {unit:'percent',invalid:['24%','401%','25000','400000','25.5%'],required:true});
  if(!strict){
    for(const [input,after]of [['25000','25%'],['400000','400%']]){
      edit([307,360],'bullet-convert-'+input,pctBullet('95%'),pctBullet(after),
        [update(pctAddress,'95%',input,{after,unit:'percent'})],{guards:['24999','400001','25001']});
    }
    for (const val of ['24999','400001','25001'])bad([307,360],'bullet-decimal-invalid-'+val,pctBullet(val),'buSzPct',{raw:val});
  }
  cycle([311,312,323],'bullet-size-pt',pp+'.buSzPts[0]@val',v=>bullets(tag('buSzPts',value(v))),['100','400000'],'buSzPts',
    {required:true,unit:'pt/100',invalid:['99','400001','1.2']});
  const numbered=(kind,start)=>bullets(tag('buAutoNum',attr('type',kind)+attr('startAt',start)));
  cycle([303,315],'start-at',pp+'.buAutoNum[0]@startAt',v=>numbered('arabicPlain',v),['1','32767'],'buAutoNum',
    {initial:'1',invalid:['0','32768','1.3']});
  cycle([304,315,319],'bullet-style',pp+'.buAutoNum[0]@type',v=>numbered(v,2),'TextAutonumberScheme','buAutoNum',
    {required:true,guards:['unknown']});
  cycle([316,319],'bullet-glyph',pp+'.buChar[0]@char',v=>bullets(tag('buChar',attr('char',v))),['●','Ⅳ','★'],'buChar',
    {required:true,invalid:[],guards:['\u0000']});
  const bulletPic=v=>bullets(tag('buBlip','',tag('blip',attr('cstate',v)+' r:embed="bullet"')));
  change([317,319],'bullet-image',pp+'.buBlip[0].blip[0]@cstate','email','print',bulletPic,{asset:true});
  bad([317],'bullet-no-image',bullets(tag('buBlip')),'buBlip');
  bad([317],'bullet-two-images',bullets(tag('buBlip','',tag('blip')+tag('blip'))),'blip');
  for(const [name,stem,domain,id]of [['u','underline','TextUnderlineType',327],['strike','strike','TextStrikeType',333],
    ['cap','capital','TextCapsType',334]])cycle([id,335],stem,rp+'@'+name,v=>textFmt(attr(name,v)),domain,'rPr',
      {initial:name==='cap'?'none':undefined,guards:['invalid']});
  for(const [id,name,lo,hi,stem]of [[320,'spc',-400000,400000,'tracking'],[322,'kern',0,400000,'kerning'],[323,'sz',100,400000,'height']]){
    cycle(id===320?[320,321,335]:[id,335],stem,rp+'@'+name,v=>textFmt(attr(name,v)),[String(lo),String(hi)],'rPr',
      {invalid:[String(lo-1),String(hi+1),'1.1'],unit:'pt/100'});
  }
  cycle([320],'tracking-measure',rp+'@spc',v=>textFmt(attr('spc',v)),['-0.5pt','5cm','4mm','3in','2pc','1pi'],'rPr',
    {unit:v=>v.slice(-2),invalid:['10px','10%']});
  cycle([36,335],'baseline',rp+'@baseline',v=>textFmt(attr('baseline',v)),['-120%','0%','175.25%'],'rPr',
    {invalid:strict?['2.5','1']:['2.5','-2147483649'],unit:'percent'});
  if(!strict)cycle([36,355],'baseline-int',rp+'@baseline',v=>textFmt(attr('baseline',v)),['-2147483648','0','2147483647'],'rPr',
    {invalid:['-2147483649','2147483648'],unit:'thousandth-percent'});
  const font=(key,attrs)=>character(tag(key,attrs));
  const face=rp+'.latin[0]';
  cycle([325,326],'pitch',face+'@pitchFamily',v=>font('latin',' typeface="Aptos"'+attr('pitchFamily',v)),'PitchFamily','latin',
    {initial:'0',invalid:['03','83','-1']});
  cycle([326],'charset',face+'@charset',v=>font('latin',' typeface="Aptos"'+attr('charset',v)),['-128','127'],'latin',
    {initial:'1',invalid:['-129','128']});
  for(const name of ['latin','ea','cs','sym','buFont']){
    const make=v=>(name==='buFont'?bullets:character)(tag(name,attr('typeface',v)));
    const key=(name==='buFont'?pp:rp)+'.'+name+'[0]@typeface';
    cycle(name==='buFont'?[324,326,314]:[324,326],'font-'+name,key,make,['','Aptos','思源黑体','+mn-lt'],name,
      {required:true,invalid:[],guards:['A\u0000B']});
  }
  cycle([326],'panose',face+'@panose',v=>font('latin',' typeface="Aptos"'+attr('panose',v)),
    ['020B0604020202020204','02020603050405020304'],'latin',{invalid:['1234','Z2345678901234567890']});
  const defaults=['dirty','err','smtClean','smtId'].map((name,i)=>({key:rp+'@'+name,expected:['true','false','true','0'][i],defaulted:true}));
  change([335,354,353,288],'regular-size',rp+'@sz','1200','2200',v=>textFmt(attr('sz',v)),{readings:defaults});
  bad([335],'font-order',character(tag('ea',' typeface="A"')+tag('latin',' typeface="B"')),'latin');
  const rtl=v=>character(tag('rtl',value(v)));
  cycle([336],'right-to-left',rp+'.rtl[0]@val',rtl,strict?['1','0','false','true']:['1','0','false','true','on','off'],'rtl',
    {initial:'0',invalid:strict?['on','off']:['yes','no']});
  for(const container of ['lnSpc','spcBef','spcAft']){
    const key=pp+'.'+container+'[0].';
    const spacing=(kind,v)=>bullets(tag(container,'',tag(kind,value(v))));
    cycle([337,340,347],container+'-points',key+'spcPts[0]@val',v=>spacing('spcPts',v),['0','158400'],'spcPts',
      {unit:'pt/100',invalid:['-1','158401','0.5'],required:true});
    cycle([338,339,347],container+'-pct',key+'spcPct[0]@val',v=>spacing('spcPct',v),['0%','1.25%','125%'],'spcPct',
      {unit:'percent',invalid:strict?['2400','-1','1.2']:['-1','13200001','1.2'],required:true});
    if(!strict)cycle([338,339,347,361],container+'-integer',key+'spcPct[0]@val',v=>spacing('spcPct',v),['0','13200000'],'spcPct',
      {unit:'thousandth-percent',invalid:['-1','13200001']});
  }
  bad([347],'line-double',bullets(tag('lnSpc','',tag('spcPct',value('75%'))+tag('spcPts',value('200')))),'spcPts');
  bad([347],'empty-spacing',bullets(tag('lnSpc')),'lnSpc');
  const tabs=(how,count=2)=>bullets(tag('tabLst','',Array.from({length:count},(_,i)=>tag('tab',attr('pos',36000*(i+1))+attr('algn',i?'l':how))).join('')));
  cycle([343,344,345],'tabs',pp+'.tabLst[0].tab[0]@algn',tabs,'TextTabAlignType','tab');
  change([345],'tabs-32',pp+'.tabLst[0].tab[0]@algn','dec','ctr',v=>tabs(v,32));
  add([345],'tab-empty',tabs('l',0));
  bad([345],'tab-overflow',tabs('ctr',33),'tab');
  const line=v=>textRuns(run+tag('br','',tag('rPr',attr('sz',v)))+run);
  change([346,353],'line-break',para+'.br[0].rPr[0]@sz','900','1350',line);
  add([346],'line-empty',textRuns(tag('br')));
  bad([346],'line-with-text',textRuns(tag('br','',word)),'t');
  const fid='{AA010000-ABAB-4242-BBAB-00AA00BB00CC}';
  const fld=(id,v)=>textRuns(run+tag('fld',attr('id',id)+attr('type','datetime1'),tag('rPr',attr('sz',v))+tag('pPr')+word)+run);
  change([352,353],'field-size',para+'.fld[0].rPr[0]@sz','1000','1600',v=>fld(fid,v));
  add([352],'field-minimal',textRuns(tag('fld',attr('id',fid))));
  bad([352],'field-no-id',fld(undefined,'1000'),'fld');
  bad([352],'field-broken-id',fld('123','1000'),'fld');
  bad([353],'paragraph-bare-text',textRuns(word),'t');
  bad([354],'empty-run',textRuns(tag('r')),'r');
  bad([354],'run-order',textRuns(tag('r','',word+tag('rPr'))),'rPr');

  return cases;
}

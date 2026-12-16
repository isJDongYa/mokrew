// Distinguish shared OMML from the narrower presentation context. Preserve
// unknown input values on adjacent edits without declaring those values legal.
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {test} from 'node:test';
import {pathToFileURL} from 'node:url';

const seeds=resolve(process.argv[2]??'dist/test-results/pptx-math-declarations');
const output=resolve(process.argv[3]??'dist/test-results/pptx-math-properties');
const fixtures=resolve(process.argv[4]??join(process.env.MOKREW_TEST1_DIR??'../../test_echo_code/test1','__echoink_document_fixtures__/pptx'));
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const load=path=>import(pathToFileURL(join(tree,'node_modules/@mokrew',path)));
const runtime='growth.document.pptx/dist/engine/pptxRuntime/';
const {createPptxDocumentSession}=await load(runtime+'session.js');
const {readOoxmlArchive,readArchiveText,writeArchiveText,writeOoxmlArchive}=await load('document/dist/opc/opc/package.js');
const {OOXML_NAMESPACE:ns}=await load('document/dist/opc/ooxml/namespaces.js');
const editions=['ecma-2016','iso-2026'];
const slide='ppt/slides/slide1.xml',props='ppt/presProps.xml';
const uri='{4599F94E-CEE6-441E-89CC-EB005ECD8F06}';
const sha=value=>createHash('sha256').update(value).digest('hex');
const extension=xml=>xml.match(/<a14:m\b[\s\S]*?<\/a14:m>/gu);
const option=(key,value)=>'<m:'+key+(value===undefined?'':' m:val="'+value+'"')+'/>';
mkdirSync(output,{recursive:true});

async function inspect(session,plan) {
  const results=[];
  for (const edition of editions) {
    const {invalidParts,math,issues}=await session.validateSchema({part:plan.part,edition,purpose:'source'});
    assert.equal(invalidParts,plan.valid?0:1,JSON.stringify(issues));
    assert.equal(math.invalidContent,plan.valid?0:1);
    if (!plan.valid) assert.ok(issues.some(row=>row.xpath?.includes('/a14:m')));
    const item=math.samples.at(-1);
    if (plan.settings) assert.deepEqual(item.settings,plan.settings);
    if (plan.label==='two-paragraphs') {
      assert.deepEqual(math.samples.slice(-2).map(e=>e.justification),[
        {declared:'right',effective:'right'},{declared:'left',effective:'right'}]);
    }
    results.push({edition,invalidParts,issues,sample:item});
  }
  return results;
}

function run(family,plan,modify) {
  const name=family+'-'+plan.label;
  test(name,async()=>{
    const source=readFileSync(plan.original?join(fixtures,plan.original):join(seeds,family+'1.pptx'));
    const entries=readOoxmlArchive(source);
    const before=readArchiveText(entries,plan.part);
    const xml=modify(before);
    if (plan.original) assert.equal(xml,before); else assert.notEqual(xml,before);
    writeArchiveText(entries,plan.part,xml);
    const file=join(output,name+'.pptx');
    writeFileSync(file,writeOoxmlArchive(entries));
    const input=readFileSync(file);
    const doc=createPptxDocumentSession(file,input);
    const record={...plan,name,family,seed:sha(source),input:sha(input),writes:[]};
    try {
      record.reports=await inspect(doc,plan);
      const initial=doc.ast();
      const command=plan.part===props ? {kind:'presentation.setShowProperties',mode:'kiosk',restartMilliseconds:12000}
        : {kind:'presentation.setShapeName',shapeId:'2',slideId:initial.presentation.slides[0].id,name:'标题 '+name};
      record.command=command;
      assert.ok(doc.apply(command).changed);
      const changed=doc.ast();
      assert.ok(doc.undo());assert.equal(doc.ast(),initial);
      assert.ok(doc.redo());assert.equal(doc.ast(),changed);
      assert.equal(doc.state().legacyFallbackCount,0);
      for (const archiveMode of ['incremental','full']) {
        const filename=name+'-'+archiveMode+'.pptx';
        const path=join(output,filename);
        writeFileSync(path,doc.serialize({archiveMode}));
        const data=readFileSync(path);
        const actual=readArchiveText(readOoxmlArchive(data),plan.part);
        assert.notEqual(xml,actual);
        // XML serializers can collapse empty start/end pairs.
        const canonical=fragment=>fragment.replace(/<m:(oMath|mathPr)><\/m:\1>/gu,'<m:$1/>');
        assert.deepEqual(extension(xml).map(canonical),extension(actual).map(canonical));
        const cold=createPptxDocumentSession(path,data);
        try {
          const model=cold.ast().presentation;
          if (plan.part===props) {
            assert.equal(model.showProperties.mode,'kiosk');
            assert.equal(model.showProperties.restartMilliseconds,12000);
          } else assert.equal(model.slides[0].elements.find(e=>e.id==='2').name,command.name);
          const reports=await inspect(cold,plan);
          record.writes.push({filename,sha256:sha(data),reports});
        } finally {cold.close()}
      }
    } finally {doc.close()}
    writeFileSync(join(output,name+'.json'),JSON.stringify(record)+'\n');
  });
}

for (const family of ['S','T']) {
  const namespace=family==='S'?ns.strictMath:ns.math;
  const channel=family==='S'?'strict':'transitional';
  const original='regressions/xsd-office-math/pptx-'+channel+'-native-office-math-declarations.pptx';
  run(family,{label:family==='S'?'P218':'P219',original,part:props,valid:true,xsd:true,settings:{brkBin:'repeat',brkBinSub:'-+'}},s=>s);
  const entry=(label,body,xsd,valid=false,settings,root='mathPr',space=namespace)=>
    run(family,{label,part:props,xsd,valid,settings},xml=>xml.replace('</p:extLst>',
      '<p:ext uri="'+uri+'"><a14:m xmlns:a14="'+ns.drawing2010+'" xmlns:m="'+space+'">'
      +'<m:'+root+'>'+body+'</m:'+root+'></a14:m></p:ext></p:extLst>'));
  for (const brkBin of ['before','after','repeat']) for (const brkBinSub of ['--','-+','+-']) {
    entry(brkBin+'-'+brkBinSub,option('brkBin',brkBin)+option('brkBinSub',brkBinSub),true,true,{brkBin,brkBinSub});
  }
  entry('empty','',true,true,{});
  entry('omitted-value',option('brkBin')+option('brkBinSub'),true,true,{});
  entry('invalid-break',option('brkBin','inside'),false);
  entry('invalid-sub',option('brkBinSub','++'),false);
  entry('swapped',option('brkBinSub','--')+option('brkBin','after'),false);
  entry('repeated',option('brkBin','before').repeat(2),false);
  entry('wrong-root','',true,false,undefined,'oMath');
  entry('wrong-space','',false,false,undefined,'mathPr','urn:other-namespace');
  entry('mathFont',option('mathFont','Cambria Math'),true);
  entry('mathFont-omitted',option('mathFont'),true);
  entry('mathFont-invalid','<m:mathFont val="A"/>',false);
  entry('lMargin',option('lMargin','720'),true);
  entry('lMargin-omitted',option('lMargin'),false);
  entry('lMargin-zero',option('lMargin','0'),true);
  entry('lMargin-distance',option('lMargin','1cm'),true);
  entry('lMargin-negative',option('lMargin','-1'),false);
  for (const [label,value,valid] of [
    ['max','18446744073709551615',true],['overflow','18446744073709551616',false],
    ['fraction','0.5',false],['negativeMeasure','-1pc',false],['invalidUnit','3px',false],
    ...['in','mm','cm','pt','pc','pi'].map(unit=>[unit,'2.5'+unit,true]),
  ]) entry('lMargin-'+label,option('lMargin',value),valid);
  for (const key of ['rMargin','preSp','postSp','interSp','intraSp','wrapIndent']) {
    entry(key,option(key,'720'),true);
    entry(key+'-omitted',option(key),false);
  }
  for (const [key,value] of [
    ['smallFrac','1'],['dispDef','true'],['defJc','centerGroup'],['wrapRight','0'],['intLim','subSup'],['naryLim','undOvr'],
  ]) entry(key,option(key,value),true);
  const rule=[['0',true],['4',true],['5',false],['-1',false],[undefined,false]];
  const amount=[['0',true],['4294967295',true],['4294967296',false],['-1',false],[undefined,false]];
  for (const [key,values] of [
    ['rSpRule',rule],['cGpRule',rule],
    ['rSp',amount],['cSp',amount],['cGp',amount],
    ['mcJc',[['left',true],['center',true],['right',true],['inside',true],['outside',true],['other',false],[undefined,false]]],
  ]) for (const [value,xsd] of values) {
    const pivot=key==='mcJc'?'</m:mcPr>':'<m:mcs>';
    run(family,{label:key+'-'+value,part:slide,xsd,valid:false},xml=>xml.replace(pivot,option(key,value)+pivot));
    if (key==='rSpRule' || key==='rSp') {
      run(family,{label:key+'-array-'+value,part:slide,xsd,valid:false},xml=>
        xml.replace('<m:ctrlPr/></m:eqArrPr>',option(key,value)+'<m:ctrlPr/></m:eqArrPr>'));
    }
  }
  run(family,{label:'two-paragraphs',part:slide,xsd:true,valid:true},xml=>{
    const index=xml.lastIndexOf('</a14:m>')+'</a14:m>'.length;
    const tail='<a14:m xmlns:m="'+namespace+'"><m:oMathPara><m:oMathParaPr><m:jc m:val="left"/></m:oMathParaPr>'
      +'<m:oMath><m:r><m:t>y</m:t></m:r></m:oMath></m:oMathPara></a14:m>';
    return xml.slice(0,index)+tail+xml.slice(index);
  });
}

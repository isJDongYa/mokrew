// Verify the PML conformance declaration independently of the namespace
// family, including existing password-to-modify metadata on the same owner.
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {test} from 'node:test';
import {pathToFileURL} from 'node:url';
import {unzipSync,zipSync} from 'fflate';

const fixtures=resolve(process.argv[2]),out=resolve(process.argv[3]);
mkdirSync(out,{recursive:true});
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const load=name=>import(pathToFileURL(join(tree,'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime',name+'.js')));
const {createPptxDocumentSession:open}=await load('session');
const {readPptxAgentView}=await load('ast/agentView');
const part='ppt/presentation.xml';
const sha=data=>createHash('sha256').update(data).digest('hex');
const files={
  P197:'xsd-declarations/pptx-v004-07-tables-and-charts.pptx',
  P199:'xsd-declarations/pptx-v004-37-strict-channel-survey.pptx',
  ...Object.fromEntries(['strict-portable','transitional-application-extension','transitional-legacy',
    'transitional-mokrew-registered-extension','transitional-portable'].map((tag,i)=>
    ['P'+(213+i),'xsd-modify-verifier/pptx-'+tag+'-modify-verifier.pptx'])),
};
const password='Mokrew 口令🧪 sample';
const read=doc=>readPptxAgentView(doc.ast(),{scope:'overview',detail:true}).pptx;
const command=declaredConformance=>({kind:'presentation.setDocumentDefaults',declaredConformance});
const enums={cryptProviderType:['rsaAES','rsaFull','custom'],cryptAlgorithmClass:['hash','custom'],cryptAlgorithmType:['typeAny','custom']};
function change(doc,action){
  const before=doc.ast();
  doc.preflight(action);
  assert.strictEqual(doc.ast(),before);
  const edit=doc.apply(action);
  assert.equal(edit.changed,true);
  const after=doc.ast();
  assert.ok(doc.undo());assert.strictEqual(doc.ast(),before);
  assert.ok(doc.redo());assert.strictEqual(doc.ast(),after);
  assert.equal(doc.state().legacyFallbackCount,0);
  return edit.changedParts;
}
const checks=async(doc,valid)=>{
  const reports=[];
  for(const edition of ['ecma-2016','iso-2026']){
    const report=await doc.validateSchema({edition,part,purpose:'source'});
    assert.equal(report.checkedParts,1);
    assert.equal(report.invalidParts,valid?0:1,JSON.stringify(report.issues.slice(0,2)));
    if(!valid)assert.ok(report.issues.some(issue=>issue.part===part&&issue.xpath));
    reports.push({edition,valid,path:report.issues[0]?.xpath});
  }
  return reports;
};
function witness(key,label,attrs={},invalid=false,blocked=false) {
  const strict=key==='P199'||key==='P213',family=strict?'strict':'transitional';
  const name=key+'-'+label,authenticated=Number(key.slice(1))>=213;
  const file=join(fixtures,'regressions',files[key]);
  const original=readFileSync(file);
  const parts=unzipSync(original);
  function source(){
    if(!Object.keys(attrs).length)return original;
    let text=Buffer.from(parts[part]).toString();
    for(const [key,value] of Object.entries(attrs)){
      const previous=text;
      text=text.replace(new RegExp(' '+key+'="[^"]+"','u'),value===null?'':' '+key+'="'+value+'"');
      assert.notEqual(text,previous);
    }
    parts[part]=Buffer.from(text);
    return zipSync(parts);
  }
  test(name,async()=>{
    const bytes=source(),input=join(out,name+'.pptx');
    writeFileSync(input,bytes);
    const doc=open(input,readFileSync(input));
    const record={name,file:files[key],family,authenticated,blocked,attrs,input:sha(bytes),source:sha(original),writes:[]};
    try {
      const first=doc.ast(),page=first.presentation.slides[0];
      const actual=read(doc);
      const initial=authenticated?undefined:Object.hasOwn(attrs,'conformance')?attrs.conformance??undefined:'strict';
      assert.equal(actual.conformance,family);
      assert.equal(actual.declaredConformance,initial==='unexpected'?'unknown':initial);
      record.initial=actual.declaredConformance;
      record.reports=await checks(doc,!invalid);
      assert.ok(!JSON.stringify(actual).match(/(?:hashData|hashValue|saltData|saltValue|cryptProviderType)/u));
      const neighbor={kind:'presentation.setSlideHidden',slideId:page.id,hidden:!page.hidden};
      if(authenticated){
        assert.throws(()=>doc.apply(neighbor),/预览|密码/u);
        assert.throws(()=>doc.assertEditable('wrong'),/预览|密码/u);
        assert.strictEqual(doc.ast(),first);
        if(blocked) {
          assert.throws(()=>doc.assertEditable(password),/预览/u);
          assert.throws(()=>doc.apply(command(family)),/预览/u);
          assert.strictEqual(doc.ast(),first);
          assert.equal(sha(readFileSync(input)),record.input);
          return;
        }
        assert.equal(doc.assertEditable(password),true);
      }
      for(const bad of ['unknown',strict?'transitional':'strict',...(strict?[null]:[])]) {
        assert.throws(()=>doc.apply(command(bad)),/package family/u);
        assert.strictEqual(doc.ast(),first);
      }
      const save=async(stage,changed,expected)=>{
        assert.equal(read(doc).declaredConformance,expected);
        for(const archiveMode of ['full','incremental']){
          const filename=name+'-'+stage+'-'+archiveMode+'.pptx',output=join(out,filename);
          writeFileSync(output,doc.serialize({archiveMode}));
          const saved=readFileSync(output),after=unzipSync(saved);
          assert.deepEqual(Object.keys(after).sort(),Object.keys(parts).sort());
          const diff=Object.keys(parts).filter(p=>!Buffer.from(parts[p]).equals(after[p])).sort();
          assert.deepEqual(diff,changed);
          const cold=open(output,saved);
          try{
            assert.equal(read(cold).conformance,family);
            assert.equal(read(cold).declaredConformance,expected);
            if(authenticated) {
              assert.throws(()=>cold.assertEditable(),/密码/u);
              assert.equal(cold.assertEditable(password),true);
            }
            const reports=await checks(cold,stage!=='adjacent'||!invalid);
            record.writes.push({filename,stage,changed,sha256:sha(saved),expected,reports});
          }finally{cold.close()}
        }
      };
      await save('adjacent',change(doc,neighbor),actual.declaredConformance);
      doc.undo();
      assert.strictEqual(doc.ast(),first);
      if(actual.declaredConformance===family) {
        assert.equal(doc.apply(command(family)).changed,false);
        if(!strict)await save('unset',change(doc,command(null)),undefined);
      }else await save('declare',change(doc,command(family)),family);
    }finally{
      doc.close();
      writeFileSync(join(out,name+'.json'),JSON.stringify(record,null,2)+'\n');
    }
  });
}
for(const key of ['P197','P199']){
  witness(key,'strict');
  witness(key,'transitional',{conformance:'transitional'});
  witness(key,'absent',{conformance:null});
  witness(key,'invalid',{conformance:'unexpected'},true);
}
for(const key of ['P213','P214','P215','P216','P217'])witness(key,'original',{},false,key==='P214');
for(const [key,values] of Object.entries(enums)) {
  witness('P215',key+'-omitted',{[key]:null});
  witness('P215',key+'-unknown',{[key]:'unknown'},true,true);
  witness('P215',key+'-unregistered',{[key]:'custom'},false,true);
  for(const value of values.slice(1))witness('P216',key+'-'+value,{[key]:value});
}

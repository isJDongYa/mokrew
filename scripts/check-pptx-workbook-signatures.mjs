// The workbook signature list must come from the exact same OPC parser and
// be re-evaluated on each input. Compare accepted ASTs, all output parts,
// and edit rejection against the previous writer and the generic writer.
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {createHash} from 'node:crypto';
import {unzipSync,zipSync} from 'fflate';

const [oldTree,newTree,inputs,output]=process.argv.slice(2);
const load=(tree,file)=>import(pathToFileURL(resolve(tree,'node_modules/@mokrew/document/dist',file+'.js')));
const [old,current]=await Promise.all([oldTree,newTree].map(async tree=>({
  ...await load(tree,'drawing/chartWorkbook'),...await load(tree,'opc/ooxml/packageModel'),...await load(tree,'opc/opc/package'),
})));
const sha=b=>createHash('sha256').update(b).digest('hex');
const report={builds:[oldTree,newTree].map(t=>readFileSync(join(t,'tree-lock.sha256'),'utf8').trim()),samples:{}};
const text=b=>Buffer.from(b).toString();
const signature='http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/signature';
function variant(bytes,kind){
  if(kind==='source')return bytes;
  const parts=unzipSync(bytes);
  const patch=(name,pattern,change)=>{
    const initial=text(parts[name]),result=initial.replace(pattern,change);
    assert.notEqual(result,initial);parts[name]=Buffer.from(result);
  };
  if(kind==='protect'){
    patch('xl/worksheets/sheet1.xml',/<\/(x:)?sheetData>/u,(_,prefix='')=>'</'+prefix+'sheetData><'+prefix+'sheetProtection sheet="true"/>');
  }else{
    const path='_xmlsignatures/sig1.xml';
    parts[path]=Buffer.from('<Signature xmlns="http://www.w3.org/2000/09/xmldsig#"/>');
    const main=kind==='root';
    const rel=main?'_rels/.rels':'xl/_rels/workbook.xml.rels';
    const target=main?path:kind==='case'?'../_XMLSIGNATURES/sIg1.xml':'../'+path;
    patch(rel,'</Relationships>','<Relationship Type="'+signature+'" Target="'+target+'" Id="signature01"/></Relationships>');
  }
  return zipSync(parts,{mtime:new Date(2026,11,16)});
}

for(const id of ['P078','P138']){
  const data=readFileSync(join(inputs,id+'.pptx')),parts=unzipSync(data);
  const path=Object.keys(parts).find(s=>s.endsWith('.xlsx'));assert(path);
  const sample=report.samples[id]={source:sha(data),path,results:{}};
  for(const variantName of ['source','root','nested','case','protect','again']){
    const bytes=variant(parts[path],variantName==='again'?'source':variantName);
    const original=sha(bytes);
    const expected=old.parseChartWorkbookAst(bytes),book=current.parseChartWorkbookAst(bytes);
    assert.deepEqual(book,expected);
    const entries=current.readOoxmlArchive(bytes);
    const signatures=current.parseOoxmlPackageModel(entries).specialParts.signatures;
    assert.deepEqual(signatures,current.discoverOoxmlDigitalSignatureParts(entries));
    const signed=['root','nested','case'].includes(variantName);
    assert.equal(signatures.length,signed?1:0);assert.equal(book.signed,signed);
    const sheet=book.sheets[0];assert.equal(sheet.protected,variantName==='protect');
    const change={sheet:sheet.name,cell:'B3',value:71};
    assert.notEqual(sheet.cells.B3.value,71);
    const values={[sheet.name.toLowerCase()+'!B3']:71};
    const writes=[()=>old.writeChartWorkbook(bytes,[change],{simpleText:true}),
      ()=>current.writeChartWorkbook(bytes,[change],{simpleText:true}),
      ()=>current.writeChartWorkbook(bytes,[change],{simpleText:true,hostFormat:'pptx'})];
    const row=sample.results[variantName]={input:original,signatures,protected:sheet.protected};
    if(signed||sheet.protected){
      const expected=signed?/digitally signed/u:/protected/u;
      assert.throws(()=>current.editChartWorkbookAst(book,values),expected);
      for(const write of writes)assert.throws(write,expected);
      row.rejected=writes.length+1;
    }else{
      const output=writes.map(fn=>fn());
      assert.deepEqual(unzipSync(output[0]),unzipSync(output[1]));
      assert.deepEqual(unzipSync(output[0]),unzipSync(output[2]));
      const changed=current.parseChartWorkbookAst(output[2]);assert.equal(changed.sheets[0].cells.B3.value,71);
      row.parts=Object.fromEntries(Object.entries(unzipSync(output[2])).map(([name,bytes])=>[name,sha(bytes)]));
    }
    assert.equal(sha(bytes),original);
  }
  assert.deepEqual(sample.results.source,sample.results.again);
}
writeFileSync(output,JSON.stringify(report,null,2)+'\n');
console.log(Object.keys(report.samples),Object.values(report.samples).map(s=>Object.keys(s.results).length));

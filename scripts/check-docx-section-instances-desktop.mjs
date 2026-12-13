// DOCX-K-181 uses a private copy of the field report. The original sample
// has one section and no footer. Attach one part, inherited after a restart.
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

export const sectionFieldFixtures=['docx-79-multipage-field-report.docx'];

function attachFooter(source) {
  const parts=unzipSync(source);
  const rel='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const ns='http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  assert.ok(!parts['word/footer1.xml']);
  const rewrite=(part,pattern,value)=>{
    const xml=strFromU8(parts[part]);
    assert.match(xml,pattern);
    parts[part]=strToU8(xml.replace(pattern,value));
  };
  rewrite('word/_rels/document.xml.rels',/<\/Relationships>/u,
    '<Relationship Id="rIdK181" Target="footer1.xml" Type="'+rel+'/footer"/></Relationships>');
  rewrite('[Content_Types].xml',/<\/Types>/u,
    '<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/></Types>');
  const fields=['PAGE','NUMPAGES','SECTION','SECTIONPAGES'].map(name=>
    '<w:fldSimple w:instr="'+name+'"><w:r><w:t>999</w:t></w:r></w:fldSimple>').join('<w:r><w:t>|</w:t></w:r>');
  parts['word/footer1.xml']=strToU8('<w:ftr xmlns:w="'+ns+'"><w:p>'+fields+'</w:p></w:ftr>');
  const layout=strFromU8(parts['word/document.xml']).match(/<w:sectPr\b[^>]*>([\s\S]*?)<\/w:sectPr>/u)[1];
  assert.match(layout,/w:start="8"/u);
  const first='<w:sectPr><w:footerReference w:type="default" r:id="rIdK181"/>'+layout.replace('w:start="8"','w:start="1"')+'</w:sectPr>';
  rewrite('word/document.xml',/<w:body>/u,'<w:body><w:p><w:pPr>'+first+'</w:pPr><w:r><w:t>Front sheet</w:t></w:r></w:p>');
  return zipSync(parts);
}

export async function checkSectionFields(context) {
  const {project,openOffice,until,evaluate,shot,resize,passed,savedChecklistSamples:out,mouseClick,
    activeDocument,host,workspace,saveDocument,reopenSavedOffice}=context;
  const [name]=sectionFieldFixtures;
  const file=join(project,name);
  const prepared=attachFooter(readFileSync(file));
  writeFileSync(file,prepared);
  const write=(name,data)=>{if(out)writeFileSync(join(out,name),data)};
  write('two-sections.docx',prepared);
  await resize(1550,936);
  const selector='.office-page footer [data-word-page-field=SECTIONPAGES]';
  await openOffice(name,selector);
  const edit='button.document-mode[aria-label="编辑"]';
  if(await evaluate('Boolean(document.querySelector('+JSON.stringify(edit)+'))'))await mouseClick(edit);
  const results={};
  async function verify(label) {
    const rows=await until(async()=>{
      const list=await evaluate(`[...document.querySelectorAll('.document-body .office-page[data-document-page]')].map(page=>({
        label:page.dataset.pageLabel,section:page.dataset.wordSection,
        fields:Object.fromEntries([...page.querySelectorAll('footer [data-word-page-field]')].map(f=>[f.dataset.wordPageField,f.textContent]))
      }))`);
      if(list.length>2 && list.every(r=>r.fields.SECTIONPAGES && r.fields.PAGE!=='999'))return list;
    },'resolve all footer instances');
    results[label]=rows;
    write('page-instances.json',JSON.stringify(results,null,2)+'\n');
    assert.equal(new Set(rows.map(r=>r.section)).size,2);
    assert.notEqual(rows[0].section,rows[1].section);
    for(const [i,row] of rows.entries()) {
      const number=i?String(i+7):'1';
      assert.equal(row.label,number);
      assert.deepEqual(row.fields,{PAGE:number,NUMPAGES:String(rows.length),SECTION:i?'2':'1',
        SECTIONPAGES:i?String(rows.length-1):'1'},label+' page '+(i+1)+' '+JSON.stringify(row));
    }
    await evaluate("document.querySelectorAll('.document-body .office-page footer')[1].scrollIntoView({block:'center'})");
    await shot('docx-k181-'+label);
  }
  await verify('open');
  const id=await activeDocument();
  const invoke=async(name,input)=>{
    let result=await host.runtime.dispatch('tool.invoke',{workspace:workspace.id,name,input:{id,...input}});
    if(result.detailResource)result=JSON.parse(host.runtime.resources.bytes(result.detailResource).toString());
    assert.ok(result.ok,result.text);
    return JSON.parse(result.text);
  };
  const paragraphId=await evaluate("document.querySelector('.document-body .office-page p[data-paragraph]').dataset.paragraph");
  const before=(await invoke('document_read',{word:{scope:'paragraph',id:paragraphId}})).content.word;
  assert.equal(before.text,'Front sheet');
  await invoke('document_edit',{revision:(await host.runtime.dispatch('document.status',{id})).revision,
    command:{kind:'word.editTextSelection',paragraphId,startOffset:0,endOffset:5,text:'Cover'}});
  const changed=async expected=>until(()=>evaluate("document.querySelector('.document-body .office-page p[data-paragraph]').textContent==="+JSON.stringify(expected)),'visible cover '+expected);
  await changed('Cover sheet');
  for(const [action,expected] of [['撤销','Front sheet'],['重做','Cover sheet']]) {
    await mouseClick('.document-ribbon:not([hidden]) button[aria-label="'+action+'"]:enabled');
    await changed(expected);
    await verify(expected==='Front sheet'?'undo':'redo');
  }
  await saveDocument();
  const saved=readFileSync(file);
  write('reopened.docx',saved);
  const part='word/footer1.xml';
  assert.deepEqual(unzipSync(saved)[part],unzipSync(prepared)[part]);
  await reopenSavedOffice(name,selector);
  await changed('Cover sheet');
  await verify('reopened');
  assert.deepEqual(results.reopened,results.open);
  passed('DOCX-K-181');
}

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
import { installed, packageFile } from '../document-check.mjs';
import assert from 'node:assert/strict';
import {join,resolve} from 'node:path';
import {readFileSync,writeFileSync,mkdirSync} from 'node:fs';
import {unzipSync,strFromU8} from 'fflate';
import {catalogs,saveReport} from '../docx-declarations.mjs';
import {artFiles,surfaceCopy,inspectSurfaces} from '../docx-border-surfaces.mjs';
import {main,sha} from '../docx-edition-inputs.mjs';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { predefinedWordPageBorder } = await installed('growth.document.docx/dist/ui/word-page-art-borders.js');
const { validateOoxmlSchema } = await installed('document/dist/opc/ooxml/schemaValidation.js');

const root=resolve(process.argv[2]),out=resolve(process.argv[3]),rows=[];
mkdirSync(out,{recursive:true});
const asset='OfficeOpenXML-WordprocessingMLArtBorders.zip';
const old=readFileSync(join(packageFile('growth.document.docx/assets/ooxml-art-borders'),asset));
const newer=readFileSync(join(process.argv[5],asset));
assert.equal(sha(old),'f9894d9a26f7b59ba2b233fe87930c9f0a1ec17967fe66f3d2ddf83b79c631ff');
assert.equal(sha(newer),'752bf24ca405bccec3c9955d718c0fd826329b39aa22e12ffe312fce1f2576b0');
const stock=unzipSync(old),current=unzipSync(newer);
assert.equal(Object.keys(stock).length,1320);
assert.deepEqual(Object.keys(stock).sort(),Object.keys(current).sort());
for(const key of Object.keys(stock))assert.deepEqual(current[key],stock[key],key);
const sides=['top','bottom','left','right','topLeft','topRight','bottomLeft','bottomRight'];
const graphs=[...catalogs(process.argv[4])];
for(const {code,read}of graphs){
  const wml=read('wml.xsd'),t=wml.named.get('simpleType:ST_Border');
  const styles=t.children[0].children.map(c=>c.attr.value);
  const art=styles.filter(key=>predefinedWordPageBorder(key,'top'));
  assert.equal(styles.length,193);assert.equal(art.length,165);
  const items=art.flatMap(key=>sides.map(side=>predefinedWordPageBorder(key,side).split('/').at(-1)));
  assert.deepEqual(items.sort(),Object.keys(stock).sort());
  rows.push({code,source:sha(code[0]==='E'?old:newer),line:t.line,styles,art,images:items.length});
}
function changed(input,saved,allowed){
  const before=unzipSync(input),after=unzipSync(saved);
  assert.deepEqual(Object.keys(before).sort(),Object.keys(after).sort());
  assert.deepEqual(Object.keys(before).filter(k=>sha(before[k])!==sha(after[k])),[allowed]);
}
function validate(bytes,family){
  const host={path:main,contentType:'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml'};
  for(const item of graphs.filter(t=>t.family===family)){
    const result=validateOoxmlSchema(new Map(Object.entries(unzipSync(bytes))),[host],family,undefined,{iso2026:item.iso2026});
    assert.equal(result.checkedParts,1);assert.deepEqual(result.issues,[]);
  }
}
for(const name of artFiles){
  const path=join(root,'__echoink_document_fixtures__','docx',name);
  const original=readFileSync(path),copy=surfaceCopy(name,original);
  const document=open(name,original),family=document.ast().word.documentFamily;
  const evidence={name,original:sha(original),derived:sha(copy),family,widths:[],refused:[]};
  const target=join(out,family+'-art.docx');
  try{
    const sections=document.ast().word.sections;
    const read=d=>d.ast().word.sections[0].pageLayout.pageBorders.edges.top;
    for(const section of sections)for(const edge of Object.values(section.pageLayout.pageBorders.edges)){
      assert.equal(edge.size,20);
      assert.equal(edge.sizeValue,20);
    }
    const edit=(style,size)=>({kind:'word.setSectionPageBorders',sectionId:sections[0].id,
      borders:{display:'allPages',offsetFrom:'page',zOrder:'front',edges:{top:{style,size,color:'#123456',space:10}}}});
    for(const [style,size] of [['apples',0],['apples',32],['palmsColor',12.5],['single',.125],['single',12.125],['custom',2]]){
      assert.throws(()=>document.apply(edit(style,size)),/Invalid DOCX (art border width|page border width|page border stroke)/u);
      assert.deepEqual(document.save(),original);
      evidence.refused.push([style,size]);
    }
    for(const [style,size,raw] of [['single',.25,2],['single',12,96],['apples',1,1],['palmsColor',31,31],['waveline',12,12]]){
      const check=d=>{
        const edge=read(d);
        assert.deepEqual([edge.style,edge.size,edge.sizeValue],[style,size,raw]);
        const xml=strFromU8(d.readPart(main));
        const token=xml.match(/<w:pgBorders\b[^>]*><w:top\b[^>]*>/u)[0];
        assert.ok(token.includes('w:sz="'+raw+'"')&&token.includes('w:val="'+style+'"'),token);
      };
      document.apply(edit(style,size));
      check(document);
      const saved=document.save();
      changed(original,saved,main);validate(saved,family);
      writeFileSync(target,saved);
      const cold=open(name,readFileSync(target));
      try{check(cold);assert.equal((await cold.validateSchema()).issueCount,0);}
      finally{cold.close();}
      evidence.widths.push({style,size,raw,sha256:sha(saved)});
      assert.ok(document.undo());
      assert.deepEqual(document.save(),original);
    }
  }finally{document.close();}
  const input=Buffer.from(copy),sample=open(name,input);
  writeFileSync(join(out,family+'-input.docx'),input);
  const result=join(out,family+'-switched.docx');
  try{
    assert.equal((await sample.validateSchema()).issueCount,0);validate(input,family);
    evidence.before=inspectSurfaces(sample.ast().word,'7F7F7F','404040');
    sample.apply({kind:'word.setDocumentTheme',colors:{accent1:'FF0000',accent2:'0000FF'}});
    evidence.after=inspectSurfaces(sample.ast().word,'FF7F7F','000040');
    const saved=sample.save();
    changed(input,saved,'word/theme/theme1.xml');
    assert.ok(sample.undo());inspectSurfaces(sample.ast().word,'7F7F7F','404040');
    assert.deepEqual(sample.save(),input);
    assert.ok(sample.redo());assert.deepEqual(sample.save(),saved);
    writeFileSync(result,saved);
    evidence.saved=sha(saved);
  }finally{sample.close();}
  const saved=readFileSync(result),cold=open(name,saved);
  try{
    validate(saved,family);
    assert.equal((await cold.validateSchema()).issueCount,0);
    assert.deepEqual(inspectSurfaces(cold.ast().word,'FF7F7F','000040'),evidence.after);
    assert.equal(cold.state().format,'docx');
  }finally{cold.close();}
  assert.deepEqual(readFileSync(path),original);
  writeFileSync(join(out,family+'.json'),JSON.stringify(evidence,null,2)+'\n');
}
saveReport(out,'border-surfaces',rows);

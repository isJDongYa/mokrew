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
import {mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {test} from 'node:test';
import {strFromU8,unzipSync} from 'fflate';

export const whatIfFixture='xlsx-100-what-if-capacity-plan.xlsx';
export const modelSheet='workbook:sheet:2';
export const one={range:'E5:F8',orientation:'column',input1:'B3'};
export const two={range:'H5:K8',orientation:'two',input1:'C3',input2:'B3'};
export const goal={target:'D3',input:'B3',goal:162,minimum:0,maximum:80};
export const singleMatrix=[[42],[82],[142]];
export const doubleMatrix=[[22,32,52],[42,62,102],[72,107,177]];
export function verifyWhatIf(book,raw) {
  const sheet=book.ast().worksheets.get(modelSheet);
  const at=ref=>sheet.cells.find(cell=>cell.reference===ref);
  assert.deepEqual(sheet.scenarios.items.map(item=>item.name),['Off shift','Test shift']);
  assert.equal(sheet.scenarios.items[0].comment,'Authored contingency case');
  assert.equal(sheet.scenarios.current,1);
  assert.equal(sheet.scenarios.show,1);
  assert.deepEqual(sheet.scenarios.items[1].inputs.map(item=>[item.reference,item.value]),[['B3','26'],['C3','4']]);
  assert.equal(at('F6').formula.kind,'dataTable');
  assert.equal(at('F6').formula.range.reference,'F6:F8');
  assert.equal(at('F6').formula.inputCell1,'B3');
  assert.equal(at('F8').formulaMembership.masterCell,'F6');
  assert.equal(at('I6').formula.twoDimensional,true);
  assert.equal(at('I6').formula.inputCell1,'C3');
  assert.equal(at('I6').formula.inputCell2,'B3');
  assert.equal(at('K8').formulaMembership.masterCell,'I6');
  assert.deepEqual(['F6','F7','F8'].map(ref=>at(ref).content.value),[42,82,142]);
  assert.equal(at('K8').content.value,177);
  assert.equal(at('B3').content.value,40);
  assert.equal(at('D3').content.value,162);
  assert.equal(at('B10').content.value,979);
  const xml=strFromU8(unzipSync(raw)['xl/worksheets/sheet2.xml']);
  assert.match(xml,/<x:f[^>]* t="dataTable"[^>]* ref="F6:F8"[^>]* r1="B3"/u);
  assert.match(xml,/<x:f[^>]* t="dataTable"[^>]* ref="I6:K8"[^>]* dt2D="1"[^>]* r1="C3"[^>]* r2="B3"/u);
}

if (process.argv[1] && import.meta.url===pathToFileURL(resolve(process.argv[1])).href) {
  const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
  const fixtures=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/xlsx');
  const output=resolve(process.argv[3]??'dist/test-results/xlsx-what-if');
  const {createXlsxDocumentSession:open}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')).href);
  const path=join(fixtures,whatIfFixture);
  const bytes=readFileSync(path);
  test('automatic Goal Seek projects only requested formula cells, then commits the bounded solution',()=>{
    const doc=open(path,bytes);
    const preview=extra=>doc.readWorkbookView({view:'what-if',sheetId:modelSheet,action:'seek',target:'D3',input:'B3',goal:122,...extra});
    const read=ref=>doc.ast().worksheets.get(modelSheet).cells.find(c=>c.reference===ref).content.value;
    try{
      const result=preview({visible:['D3','F5','B10']});
      assert.equal(result.proposed,40);
      assert.deepEqual(result.preview,[{ref:'D3',value:122},{ref:'F5',value:122}]);
      assert.equal(preview({goal:-58}).proposed,-20);
      assert.equal(preview({goal:62}).proposed,20);
      assert.equal(preview({goal:30000002}).proposed,10000000);
      assert.equal(preview({minimum:0,maximum:35}).found,false);
      assert.throws(()=>preview({minimum:0}),/上界/u);
      assert.equal(preview({input:'B10'}).found,false);
      assert.equal(read('B3'),20);assert.equal(read('D3'),62);
      const {proposed,minimum,maximum}=result;
      doc.apply({kind:'sheet.applyGoalSeek',sheetId:modelSheet,target:'D3',input:'B3',goal:122,proposed,minimum,maximum});
      assert.equal(read('B3'),40);assert.equal(read('D3'),122);
      assert.ok(doc.undo());assert.equal(read('B3'),20);assert.equal(read('D3'),62);
    }finally{doc.close()}
  });
  test('reopen native scenarios and single/dual variable tables after applying a real goal-seek result',()=>{
    const source=open(path,bytes);
    const invoke=(kind,fields={})=>source.apply({kind,sheetId:modelSheet,...fields});
    const preview=(action,fields={})=>source.readWorkbookView({view:'what-if',action,sheetId:modelSheet,...fields});
    invoke('sheet.saveWhatIfScenario',{name:'Test shift',inputs:[{reference:'B3',value:'26'},{reference:'C3',value:'4'}]});
    assert.equal(preview('scenarios').current,0);
    assert.throws(()=>invoke('sheet.saveWhatIfScenario',{name:'Test shift',inputs:[{reference:'B3',value:'26'}]}),/同名/u);
    invoke('sheet.applyWhatIfScenario',{name:'Test shift'});
    assert.deepEqual(preview('table',one).rows,singleMatrix);
    invoke('sheet.createWhatIfTable',one);
    assert.deepEqual(preview('table',two).rows,doubleMatrix);
    invoke('sheet.createWhatIfTable',two);
    assert.equal(preview('seek',goal).proposed,40);
    assert.equal(preview('seek',{...goal,goal:10000}).found,false);
    assert.throws(()=>invoke('sheet.applyGoalSeek',{...goal,proposed:41}),/重新预览/u);
    invoke('sheet.applyGoalSeek',{...goal,proposed:40});
    const result=source.save();
    const reopened=open(path,result);
    verifyWhatIf(reopened,result);
    mkdirSync(output,{recursive:true});
    writeFileSync(join(output,'xlsx-100-native-what-if-reopened.xlsx'),result);
    reopened.apply({kind:'sheet.setCell',sheet:modelSheet,cell:'C3',value:5});
    const refreshed=open(path,reopened.save());
    const cell=ref=>refreshed.ast().worksheets.get(modelSheet).cells.find(cell=>cell.reference===ref);
    assert.equal(cell('F6').content.value,52);
    assert.equal(cell('F8').content.value,177);
    assert.equal(cell('I6').content.value,22);
    assert.equal(cell('K8').content.value,177);
    assert.equal(cell('D3').content.value,202);
    refreshed.close();
    reopened.close();
    source.close();
  });
}

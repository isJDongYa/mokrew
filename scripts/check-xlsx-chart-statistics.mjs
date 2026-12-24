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
import { tree } from './document-check.mjs';
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {test} from 'node:test';
import {pathToFileURL} from 'node:url';

const fixtures=resolve(process.env.MOKREW_XLSX_FIXTURES??'../../test_echo_code/test1/__echoink_document_fixtures__/xlsx');
const load=path=>import(pathToFileURL(join(tree,'node_modules/@mokrew',path)));
const {createXlsxDocumentSession:open}=await load('growth.document.xlsx/dist/engine/xlsxRuntime/session.js');
const {seriesErrors,trendCurve,trendSamples}=await load('growth.document.xlsx/dist/ui/sheet-chart-statistics.js');
const x=i=>i+1;
const near=(value,n)=>assert.ok(Math.abs(value-n)<1e-8,String(value));
const series=(values,...missing)=>({values,missing:new Set(missing)});

test('Trendline windows ignore gaps and extrapolate on the independent axis',()=>{
 const points=series([2,4,0,8,10],2);
 assert.deepEqual(trendSamples(points,{type:'movingAvg',period:3},x),[{x:4,y:14/3},{x:5,y:22/3}]);
 assert.deepEqual(trendSamples(points,{type:'linear',forward:2},x),[{x:1,y:2},{x:7,y:14}]);
 assert.deepEqual(trendSamples(points,{type:'linear',intercept:0},x),[{x:1,y:2},{x:5,y:10}]);
 const fit=trendSamples(series([2,4,8]),{type:'exp',forward:1,backward:1},x);
 near(fit[0].y,1);near(fit.at(-1).y,16);near(fit[36].y,4);
 assert.deepEqual(trendSamples(series([0,1]),{type:'exp'},x),[]);
 assert.deepEqual(trendSamples(points,{type:'linear'},()=>0),[]);
});
test('Forecast equation shares the fitted coefficients, respects gaps and preserves an authored label',()=>{
 const settings={type:'linear',forward:2,backward:1,displayEquation:true};
 const data=series([7,11,9,16]);
 assert.deepEqual(trendCurve(data,{...settings,intercept:0},x),{
   points:[{x:0,y:0},{x:6,y:24}],equation:'y = 4x + 0'
 });
 assert.equal(trendCurve(series([1,99,5,7],1),settings,x).equation,'y = 2x − 1');
 assert.equal(trendCurve(data,{...settings,equationLabel:'Current estimate'},x).equation,'Current estimate');
 assert.equal(trendCurve(data,{...settings,displayEquation:false},x).equation,undefined);
 assert.deepEqual(trendCurve(series([1]),settings,x),{points:[]});
});
test('Percentages, sample deviation and standard errors respect direction, sign and missing data',()=>{
 const points=series([-2,1,90,4],2);
 const bars=(type,amount=1,sign='both')=>seriesErrors(points,[{direction:'y',type,amount,sign}]);
 assert.deepEqual(bars('percentage',10,'minus')[0],{index:0,high:-2,low:-2.2,caps:true});
 const dev=bars('stdDev',2);
 assert.deepEqual(dev.map(b=>b.index),[0,1,3]);assert.ok(dev.every(b=>b.low===-5&&b.high===7));
 near(bars('stdErr')[2].low,4-3/Math.sqrt(3));
 assert.deepEqual(seriesErrors(series([8]),[{type:'stdErr',direction:'y'}]),[]);
});
test('The two native chart series remain independent through either compiler',async()=>{
 const name='xlsx-07-native-charts.xlsx',doc=open(name,readFileSync(join(fixtures,name)));
 const sheet=d=>d.readWorkbookView({view:'workbench'}).workbook.sheets[0];
 const plots=d=>sheet(d).drawings[0].chart.plots;
 const base={sheetId:sheet(doc).id,drawingId:sheet(doc).drawings[0].id};
 const fit=(trendType,args={})=>({...base,kind:'sheet.setChartTrendline',seriesIndex:0,trendType,...args});
 const error=(errorType,args={})=>({...base,kind:'sheet.setChartErrorBars',seriesIndex:1,errorType,...args});
 try{
   const source=plots(doc);
   const batch={kind:'document.batch',commands:[fit('exp'),fit('linear',{forward:2}),fit('movingAvg',{period:3}),error('percentage',{amount:8.5})]};
   doc.apply(batch);
   const final=plots(doc),[first,second]=final[0].series;
   assert.equal(first.errorBars,undefined);assert.equal(second.trendlines,undefined);
   assert.equal(second.errorBars[0].amount,8.5);assert.equal(first.trendlines.length,3);
   doc.undo();assert.deepEqual(plots(doc),source);doc.redo();assert.deepEqual(plots(doc),final);
   for(const mode of ['incremental','full']){
     const copy=open(name,doc.compile({mode}).bytes);
     try{
       assert.deepEqual(plots(copy),final);
       assert.equal((await copy.validateSchema({})).invalidParts,0);
     }finally{copy.close()}
   }
 }finally{doc.close()}
});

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
import { documentCheck } from '../document-check.mjs';
import assert from 'node:assert/strict';
import {after,test} from 'node:test';
import {readFileSync,writeFileSync} from 'node:fs';
import {resolve} from 'node:path';
import {financeRows,xlsxFinanceSheets} from '../xlsx-finance-cases.mjs';
import {securitiesFixture,xlsxSecuritiesSheets} from '../xlsx-securities-cases.mjs';
import {batch,blank,formula,open,range,read,recalc,round,set,sha,sheet} from '../xlsx-function-roundtrip.mjs';

const checkFiles = documentCheck('xlsx', 'finance-functions');
// Finance (02, group 6). Check quoted inputs against arithmetic independent
// of the engine. Compare every saved formula and result before and after recalc.

const file='finance.xlsx',options={preview:false},output=checkFiles.output + '/report.json',report={};
const bad='#VALUE!',num='#NUM!',div='#DIV/0!',na='#N/A';
const sum=a=>a.reduce((s,v)=>s+v,0);
const serial=(year,month,day,system='1900')=>
  (Date.UTC(year,month-1,day)-Date.UTC(system==='1900'?1899:1904,system==='1900'?11:0,system==='1900'?30:1))/86400000;
const exprName=expr=>expr.split('(')[0].replace(/^_xlfn\./u,'');
const cells=items=>items.map(([expr,expected],i)=>['H'+(i+1),expr,expected]);
const install=(s,cases)=>batch(s,...cases.map(([r,e])=>formula(r,e)));
const solver=(s,cell)=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'calculation',sheetId:sheet,cell}}).xlsx.solver;
function book(label,fn,system='1900'){
  test(label,()=>{
    const s=blank(file,options);
    try{
      if(system==='1904')s.apply({kind:'workbook.setProperties',dateSystem:system,commandVersion:1,argumentProfile:'dateSystem='+system});
      fn(s);
    }finally{s.close()}
  });
}
function constants(s,items,check=()=>{}){
  const cases=cells(items);
  install(s,cases);
  return round(s,file,options,cases,t=>check(t,cases));
}
// Only the inputs may change between states. A stale result that happens
// to be correct in the first state will fail on at least one later read.
function transitions(s,inputs,build,inspect=()=>{}){
  const states=[...inputs,inputs[0]].map((values,i)=>{
    const {commands=[],items}=build(values);
    const cases=cells(items);
    if(!i)install(s,cases);
    batch(s,...commands);
    const checked=round(s,file,options,cases,t=>inspect(t,cases,values));
    const diagnostics=cases.flatMap(([cell,expr])=>{
      const detail=solver(s,cell);
      const rootName=exprName(expr);
      if (['YIELD','ODDFYIELD','IRR','XIRR'].includes(rootName)){
        assert.equal(detail?.name,rootName,expr);
        assert.equal(detail.status,'converged');
        assert.ok(detail.normalizedResidual<=2e-13);
      }
      return detail?[[cell,expr,detail]]:[];
    });
    return {inputs:values,...checked,...(diagnostics.length?{diagnostics}:{})};
  });
  const last=states.at(-1);
  for(const state of states)assert.deepEqual(state.cases.map(c=>c.slice(0,2)),last.cases.map(c=>c.slice(0,2)));
  assert.deepEqual(states[0].values,last.values);
  return states;
}

function amortize(principal,rate,n,due,balloon=0){
  const times=Array.from({length:n},(_,i)=>i+1-due);
  const payment=-(principal+balloon/(1+rate)**n)/sum(times.map(k=>(1+rate)**-k));
  let balance=principal;
  const interest=[],principalPart=[];
  for(const k of times){
    const charge=k===0?0:balance*rate;
    interest.push(-charge);
    principalPart.push(payment+charge);
    balance+=charge+payment;
  }
  assert.ok(Math.abs(balance*(due?1+rate:1)+balloon)<1e-9);
  return {payment,interest,principalPart};
}

book('annuity balances for advance and arrears, quote units and compound rates',s=>{
  report.payments=transitions(s,[[1000,.05,1.02,1.125],[1500,.08,2.04,2.25]],([pv,r,quote,usd])=>{
    const items=[];
    for(const due of [0,1]){
      const {payment,interest,principalPart}=amortize(pv,r,4,due);
      items.push(['PMT(A2,4,A1,0,'+due+')',payment]);
      for(let k=1;k<=4;k++){
        items.push(['IPMT(A2,'+k+',4,A1,0,'+due+')',interest[k-1]],
          ['PPMT(A2,'+k+',4,A1,0,'+due+')',principalPart[k-1]]);
      }
      for(const [a,b] of [[1,4],[2,3]]){
        items.push(['CUMIPMT(A2,4,A1,'+a+','+b+','+due+')',sum(interest.slice(a-1,b))],
          ['CUMPRINC(A2,4,A1,'+a+','+b+','+due+')',sum(principalPart.slice(a-1,b))]);
      }
      const terms=Array.from({length:4},(_,i)=>i+1-due);
      items.push(['PV(A2,4,-100,A1,'+due+')',sum(terms.map(k=>100/(1+r)**k))-pv/(1+r)**4],
        ['FV(A2,4,-100,A1,'+due+')',sum(terms.map(k=>100*(1+r)**(4-k)))-pv*(1+r)**4],
        ['NPER(A2,-200,A1,0,'+due+')',-Math.log(1-r*pv/(200*(1+r*due)))/Math.log(1+r)]);
    }
    items.push(['ISPMT(A2,1,4,A1)',-.75*pv*r],['EFFECT(A2,4)',(1+r/4)**4-1],
      ['NOMINAL(A2,4)',4*((1+r)**.25-1)],['_xlfn.PDURATION(A2,100,121)',Math.log(1.21)/Math.log(1+r)],
      ['_xlfn.RRI(2,100,A1)',Math.sqrt(pv/100)-1],['DOLLARDE(A3,16)',usd],['DOLLARFR(A4,16)',quote]);
    return {commands:[range('A1',[[pv],[r],[quote],[usd]])],items};
  });
});

book('lump sums, missing payments, zero rate, timing truncation, balloon, invalid periods and quotes',s=>{
  const loan=amortize(800,.06,6,1,100);
  report.paymentLimits=constants(s,[
    ['PV(.1,2,,121)',-100],['FV(.1,2,,100)',-121],['FV(.1,2.9,-10,0,1.1)',23.1],
    ['PV(.1,2,,-121,1.9)',100],['PV(0,4,-20)',80],['FV(0,4,-20)',80],['PMT(0,5,100)',-20],
    ['NPER(0,-25,100)',4],['NPER(0,0,100)',div],['NPER(.1,100,100,0,2)',num],
    ['PV(.1,2,,)',bad],['FV(.1,2,,)',bad],['FV(.1,2,-10,100,2)',num],['PV(.1,2,-10,100,2)',num],
    ['PMT(.1,0,100)',div],['PMT(.1,2,100,0,2)',num],['PMT(.06,6,800,100,1.8)',loan.payment],
    ['IPMT(.06,2,6,800,100,1.1)',loan.interest[1]],['PPMT(.06,2,6,800,100,1.1)',loan.principalPart[1]],
    ['IPMT(.1,0,4,100)',num],['PPMT(.1,5,4,100)',num],['IPMT(0,3,4,100)',0],['PPMT(0,3,4,100)',-25],
    ['CUMIPMT(.1,2.9,100,1,2,1.9)',-100/21],['CUMPRINC(.1,2.9,100,1,2,1.9)',-100],
    ['CUMIPMT(0,4,100,1,4,0)',num],['CUMPRINC(.1,4,100,3,2,0)',num],
    ['CUMPRINC(.1,4,100,0,2,0)',num],['CUMIPMT(.1,4,-1,1,2,0)',num],
    ['CUMIPMT(.1,4,100,1,2,2)',num],['CUMPRINC(.1,4,100,1,2,2)',num],
    ['ISPMT(.1,0,4,100)',-10],['ISPMT(.1,4,4,100)',0],['ISPMT(.1,1,0,100)',div],
    ['ISPMT(.1,-1,4,100)',num],['ISPMT(.1,5,4,100)',num],
    ['EFFECT(.1,2.8)',.1025],['EFFECT(0,2)',num],['EFFECT(.1,.9)',num],
    ['NOMINAL(.1025,2.8)',.1],['NOMINAL(-.1,2)',num],['NOMINAL(.1,0)',num],
    ['_xlfn.PDURATION(2.5%,2000,2200)',Math.log(1.1)/Math.log(1.025)],
    ['_xlfn.PDURATION(.025/12,1000,1200)',Math.log(1.2)/Math.log(1+.025/12)],
    ['_xlfn.PDURATION(.1,100,121)',2],['_xlfn.PDURATION(.1,121,100)',-2],
    ['_xlfn.PDURATION(0,100,121)',num],['_xlfn.PDURATION(.1,-1,121)',num],['_xlfn.PDURATION("x",100,121)',bad],
    ['_xlfn.RRI(96,10000,11000)',1.1**(1/96)-1],
    ['_xlfn.RRI(2,100,121)',.1],['_xlfn.RRI(2,100,81)',-.1],['_xlfn.RRI(0,100,121)',num],
    ['_xlfn.RRI(2,0,121)',num],['_xlfn.RRI(2,100,"x")',bad],
    ['DOLLARDE(-1.02,16.9)',-1.125],['DOLLARFR(-1.125,32)',-1.04],['DOLLARDE(1.1,32)',1.3125],
    ['DOLLARDE(1.02,0)',div],['DOLLARFR(1.02,0.9)',div],['DOLLARDE(1.02,-1)',num],['DOLLARFR(1.02,-1)',num],
    ['FV(.5,10000,0)',0],['PV(-.5,10000,0)',0],['IPMT(-.5,1,2000,1000)',500],
    ['PMT(1/0,4,100)',div],['NPER(.1,NA(),100)',na],
  ]);
});

const discounted=(rate,values,years)=>sum(values.map((v,i)=>v/(1+rate)**years[i]));
function residual(rate,values,years){
  const pv=values.map((v,i)=>v/(1+rate)**years[i]);
  return Math.abs(sum(pv))/sum(pv.map(Math.abs));
}
book('timed and periodic cash flows, reinvestment, solved rates and independently discounted residuals',s=>{
  report.flows=transitions(s,[[20,90,.04],[50,95,.07]],([second,last,rate])=>{
    const flow=[-100,second,last];
    const root=(second+Math.sqrt(second**2+400*last))/200-1;
    return {
      commands:[range('A1',[[-100,45000,rate],[second,45365,null],[last,45730,-.1]])],
      items:[
        ['IRR(A1:A3)',root],['XIRR(A1:A3,B1:B3)',root],
        ['NPV(C1,A1:A3)',discounted(rate,flow,[1,2,3])],
        ['XNPV(C1,A1:A3,B1:B3)',discounted(rate,flow,[0,1,2])],
        ['MIRR(A1:A3,.05,C1)',Math.sqrt((second*(1+rate)+last)/100)-1],
        ['FVSCHEDULE(100,C1:C3)',90*(1+rate)],
        ['NPV(C1,A2:A3)+A1',discounted(rate,flow,[0,1,2])],
        ['XNPV(XIRR(A1:A3,B1:B3),A1:A3,B1:B3)',0],
        ['NPV(IRR(A1:A3),A1:A3)',0],
      ],
    };
  },(t,cases,[second,last])=>{
    for(const [cell] of cases.slice(0,2))assert.ok(residual(read(t,cell).value,[-100,second,last],[0,1,2])<1e-11);
  });
});

book('IRR and XIRR root selection, repeated dates, unsorted later flows, unreachable and unrepresentable roots',s=>{
  const dual='{-100,230,-132}',dates='{43000,43365,43730}';
  const unsorted='{-100,121,0},{43000,43730,43365}';
  const dated='{-100,40,70},{43000,43365,43365}';
  const checks=[
    ['IRR('+dual+',.12)',.1],['IRR('+dual+',.19)',.2],
    ['XIRR('+dual+','+dates+',.12)',.1],['XIRR('+dual+','+dates+',.19)',.2],
    ['IRR({-100,110})',.1],['XIRR('+unsorted+')',.1],
    ['XIRR('+dated+')',.1],['XNPV(.1,'+unsorted+')',0],['XNPV(.1,'+dated+')',0],
    ['IRR({-110,100})',-1/11],['XIRR({-110,100},{43000,43365})',-1/11],
    ['XIRR({-100,110},{43000.9,43365.1})',.1],
    ['IRR({-1,1,-1})',num],['XIRR({-1,1,-1},'+dates+')',num],
    ['IRR({-1,0.000000000000001})',num],['XIRR({-1,0.000000000000001},{43000,43365})',num],
    ['IRR({1,2,3})',num],['XIRR({-1,-2,-3},'+dates+')',num],
    ['XIRR({-100,110},{43000,43000})',num],['IRR({-1,2},-1)',num],
    ['XIRR({-100,110},{43000,42000})',num],['XIRR({-100,110},'+dates+')',num],
    ['XIRR({-100,110},{42000,"x"})',bad],['XIRR({-100,110},{42000,3000000})',num],
    ['XNPV(.1,{-100,110},{43000,42000})',num],['XNPV(.1,{-100,110},'+dates+')',num],
    ['XNPV(.1,{-100,110},{42000,"x"})',bad],['XNPV(.1,{-100,110},{42000,3000000})',num],
    ['XNPV(.1,{100,110},{43000,43365})',num],['XNPV(0,{-100,110},{43000,43365})',num],
    ['XNPV(-.1,{-100,110},{43000,43365})',num],['XNPV(.1,{-100,110},{43000.9,43365.1})',0],
    ['XNPV(.1,{-100,110},{43000,43100})',-100+110/1.1**(100/365)],
    ['XIRR({-100,110},{43000,43100})',1.1**(365/100)-1],
    ['XIRR({-100,110},{43000,43365},-1)',num],
  ];
  const verified=constants(s,checks,(t,cases)=>{
    for(const [cell] of cases.slice(0,4))assert.ok(residual(read(t,cell).value,[-100,230,-132],[0,1,2])<1e-11);
  });
  const diagnostics=verified.cases.map(([cell])=>[cell,solver(s,cell)]).filter(([,detail])=>detail);
  for(const [cell,detail] of diagnostics){
    const [,expr,expected]=verified.cases.find(([c])=>c===cell);
    assert.equal(detail.name,exprName(expr));
    if(typeof expected==='number'){
      assert.equal(detail.status,'converged',cell);
      assert.ok(detail.normalizedResidual<=2e-13);
    }
  }
  for(const r of ['H13','H14'])assert.equal(solver(s,r).method,'no-bracket');
  for(const r of ['H15','H16']){
    assert.equal(solver(s,r).status,'not-converged');
    assert.ok(solver(s,r).normalizedResidual>2e-13);
  }
  for(const r of ['H17','H18'])assert.equal(solver(s,r).reason,'cash-flow-sign');
  assert.equal(solver(s,'H19').reason,'same-date');
  report.rootLimits={...verified,diagnostics};
});

book('direct scalar versus sparse ranges, schedules, invalid dates and mixed inputs',s=>{
  batch(s,range('A1',[[-100,.1],[null,null],[true,'x'],['25',.2],[110,null]]),
    range('D1',[[-100,45000],[null,45100],[110,45365]]),
    range('F1',[[-100],['25'],[true],[null],[110]]),formula('B5','NA()'));
  report.sparse=constants(s,[
    ['IRR(A1:A5)',.1],['MIRR(A1:A5,.04,.1)',.1],
    ['NPV(.1,A1:A5)',0],['NPV(.1,F1:F1048576)',0],
    ['NPV(.1,1,TRUE,"2",NA(),2)',discounted(.1,[1,1,2,2],[1,2,3,4])],
    ['NPV(.1,{-1,2,#N/A})',-1/1.1+2/1.1**2],['NPV(-1,10)',div],['NPV(-2,100,300)',200],
    ['NPV(0,100,200)',300],['NPV(.1,,100)',100/1.1**2],
    ['NPV(.1,100,,200)',100/1.1+200/1.1**3],['NPV(.1,100,NA(),200)',100/1.1+200/1.1**2],['NPV("x",100)',bad],
    ['FVSCHEDULE(100,B1:B2)',110],['FVSCHEDULE(100,B1:B3)',bad],
    ['FVSCHEDULE(100,B4:B5)',bad],['FVSCHEDULE(100,{0.1,#N/A})',bad],
    ['FVSCHEDULE(100,{0.1,-1,.5})',0],['FVSCHEDULE(100,{-2,.5})',-150],
    ['MIRR({1,2},.1,.1)',div],['MIRR({-1,-2},.1,.1)',div],
    ['MIRR({-80,100,-20,50},.1,.2)',((100*1.2**2+50)/(80+20/1.1**2))**(1/3)-1],
    ['XIRR(D1:D3,E1:E3)',num],['XNPV(.1,D1:D3,E1:E3)',num],
    ['XNPV(.1,{-1,"2"},{43000,43365})',bad],['XIRR({-1,"2"},{43000,43365})',bad],
    ['IRR(,0.1)',bad],['MIRR({-1,2},,.1)',bad],['FVSCHEDULE(,B1:B2)',bad],
    ['NPV(,1)',bad],['XIRR(,{43000,43365})',bad],['XNPV(,{-100,110},{43000,43365})',bad],
  ]);
});

book('depreciation by period with independent balances, French first-period proration and clipping',s=>{
  report.assets=transitions(s,[[1000],[2000]],([cost])=>{
    const source='A1,DATE(2024,1,1),DATE(2024,7,1),100,';
    const items=[
      ['SLN(A1,100,5)',(cost-100)/5],['SYD(A1,100,5,2)',(cost-100)*4/15],
      ['AMORDEGRC('+source+'0,.2)',cost*.2],['AMORDEGRC('+source+'1,.2)',cost*.8*.4],
      ['AMORLINC('+source+'0,.2)',cost*.1],['AMORLINC('+source+'1,.2)',cost*.2],
      ['AMORLINC('+source+'5,.2)',Math.max(0,cost*.1-100)],
      ['VDB(A1,0,5,0,.5)',.2*cost],['VDB(A1,0,5,4,5)',.108*cost],
      ['VDB(A1,0,5,4,5,2,TRUE)',.4*.6**4*cost],['VDB(A1,0,5,0,5)',cost],
    ];
    let book=cost;
    for(let i=1;i<=6;i++){
      const charge=book*.5*([1,6].includes(i) ? .5 : 1);
      items.push(['DB(A1,A1/32,5,'+i+',6)',charge]);
      book-=charge;
    }
    book=cost;
    for(let i=1;i<=5;i++){
      const charge=Math.min(book-100,book*.4);
      items.push(['DDB(A1,100,5,'+i+')',charge]);
      book-=charge;
    }
    return {commands:[set('A1',cost)],items};
  });
});
book('depreciation defaults, zero flags, end periods and invalid dates',s=>{
  const sample='2400,DATE(2008,8,19),DATE(2008,12,31),300,1,0.15,1';
  const items=[
    ['AMORDEGRC('+sample+')',776],['AMORLINC('+sample+')',360],
    ['AMORDEGRC(1000,45000,45180,100,0,.4,2)',num],
    ['AMORDEGRC(1000,45000,45180,100,0,.25,2)',188],
    ['AMORDEGRC(1000,45000,45180,100,0,.125,2)',156],
    ['AMORDEGRC(1000,45000,45180,100,10,.2,2)',0],
    ['AMORLINC(1000,45000,45180,100,10,.2,2)',0],
    ['DB(1000,31.25,5,1)',500],['DB(1000,31.25,5,6)',num],['DB(1000,31.25,5,1,0)',num],
    ['DB(1000,31.25,5,1,13)',num],['DB(-1,0,5,1)',num],
    ['DDB(1000,100,5,1,1.5)',300],['DDB(1000,100,5,1,0)',num],
    ['DDB(1000,100,5,0)',num],['DDB(1000,100,5,6)',num],['DDB(1000,100,-1,1)',num],
    ['SLN(30000,7500,10)',2250],['SLN(100,100,4)',0],['SLN(1,0,0)',div],
    ['SYD(30000,7500,10,1)',22500*10/55],['SYD(30000,7500,10,10)',22500/55],
    ['SYD(100,10,5,0)',num],['SYD(100,10,5,6)',num],['SYD(100,10,0,1)',num],
    ['VDB(2400,300,10,0,.875,1.5)',315],['ROUND(VDB(2400,300,120,6,18,1.5),2)',311.81],
    ['VDB(1000,0,5,2,2)',0],['VDB(1000,100,5,.5,1.5)',320],
    ['VDB(1000,0,5,4,5,,TRUE)',51.84],
    ['VDB(1000,0,5,3,2)',num],['VDB(1000,0,5,1,6)',num],['VDB(1000,0,5,1,2,0)',num],
  ];
  for(const name of ['AMORDEGRC','AMORLINC']){
    for(const args of ['1000,-1,45180,100,0,.2','1000,45000,45180,100,0,.2,5',
      '1000,45000,45180,100,-1,.2','1000,45000,45180,100,1,-.2'])items.push([name+'('+args+')',num]);
  }
  const db=[186083.33,259639.42,176814.44,120410.64,81999.64,55841.76,15845.10];
  for(const [i,value] of db.entries())items.push(['ROUND(DB(1000000,100000,6,'+(i+1)+',7),2)',value]);
  report.assetLimits=constants(s,items);
});

book('annual securities and accrued coupon with and without first-period interest',s=>{
  report.annual=transitions(s,[[90,10],[150,11]],([days,month])=>{
    const t=days/360;
    const cash=100*(1+.06*(t+.25)),accrued=1.5;
    const dates='45000,45000+A1,';
    const accrual='DATE(2024,1,1),DATE(2024,7,1),DATE(2024,A2,1),.06,,2';
    return {commands:[range('A1',[[days],[month]])],items:[
      ['ACCRINT('+accrual+')',5*(month-1)],['ACCRINT('+accrual+',0,FALSE)',5*(month-7)],
      ['ACCRINTM('+dates+'.06,,2)',60*t],
      ['DISC('+dates+'98,100,2)',2/100/t],['INTRATE('+dates+'98,100,2)',2/98/t],
      ['PRICEDISC('+dates+'.05,100,2)',100*(1-.05*t)],
      ['YIELDDISC('+dates+'98,100,2)',2/98/t],['RECEIVED('+dates+'1000,.05,2)',1000/(1-.05*t)],
      ['PRICEMAT('+dates+'44910,.06,.05,2)',cash/(1+.05*t)-accrued],
      ['YIELDMAT('+dates+'44910,.06,98,2)',(cash/(98+accrued)-1)/t],
      ['YIELDMAT('+dates+'44910,.06,PRICEMAT('+dates+'44910,.06,.05,2),2)',.05],
      ['DISC('+dates+'PRICEDISC('+dates+'.05,100,2),100,2)',.05],
    ]};
  });
});

book('day-count conventions, date truncation, leap day, default par and invalid security inputs',s=>{
  const issue='DATE(2024,1,1)',first='DATE(2024,7,1)',before='DATE(2024,4,1)',after='DATE(2024,10,1)';
  const keys=[['ACCRINTM','.06,1000'],['DISC','98,100'],['INTRATE','98,100'],['PRICEDISC','.05,100'],
    ['YIELDDISC','98,100'],['RECEIVED','1000,.05'],['PRICEMAT','44910,.06,.05'],['YIELDMAT','44910,.06,98']];
  const items=[
    ['ACCRINT('+issue+','+first+','+before+',.06,,2,0,FALSE)',15],
    ['ACCRINT('+issue+','+first+','+after+',.06,,2,0,TRUE)',45],
    ['ACCRINT('+issue+','+first+','+before+',.06,2000,2,1)',30],
    ['ACCRINTM('+issue+','+first+',.06)',30],
    ['ACCRINTM(DATE(2024,2,29),DATE(2024,3,31),.36,1000,0)',31],
    ['ACCRINTM(DATE(2024,2,29),DATE(2024,3,31),.36,1000,4)',30],
    ['ACCRINTM(DATE(2024,1,1),DATE(2024,2,28),.36,1000,0)',59],
    ['DISC(DATE(2024,2,28),DATE(2024,3,2),99,100,1)',.01*366/3],
    ['DISC(DATE(2023,2,28),DATE(2023,3,2),99,100,1)',.01*365/2],
    ['DISC(45000.99,45090.01,98,100,2.9)',.08],
    ['RECEIVED(45000,45100,1000,3.65,3)',num],
    ['RECEIVED(45000,45100,1000,3.66,3)',num],
    ['DISC(45000,45100,0,100,2)',num],['INTRATE(45000,45100,0,100,2)',num],
    ['PRICEDISC(45000,45100,0,100,2)',num],['YIELDDISC(45000,45100,98,0,2)',num],
    ['PRICEMAT(45000,45100,44910,.06,-.1,2)',num],['YIELDMAT(45000,45100,45001,.06,98,2)',num],
    ['ACCRINTM(45000,45100,.06,0)',num],['ACCRINTM(45000,45100,0)',num],
    ['ACCRINT(45000,45100,45000,.06,,2)',num],['ACCRINT(45000,45100,45080,.06,,3)',num],
    ['ACCRINT(45000,45100,45080,.06,,2,5)',num],['ACCRINT(45000,45100,45080,.06,0,2)',num],
    ['ACCRINT(45000,45100,45080,0,,2)',num],['ACCRINT(45000,-1,45080,.06,,2)',num],
    ['ACCRINT(45000,45100,45080,.06,1000)',bad],
  ];
  for(const [name,args] of keys){
    for(const dates of ['45000,45000','45000,44999','-1,45001'])items.push([name+'('+dates+','+args+',2)',num]);
    items.push([name+'(45000,45090,'+args+',5)',num]);
  }
  for(const [basis,t] of [90/360,91/366,91/360,91/365,90/360].entries()){
    const pair=issue+','+before;
    items.push(['ACCRINTM('+pair+',.06,, '+basis+')',60*t],
      ['PRICEDISC('+pair+',.05,100,'+basis+')',100*(1-.05*t)],
      ['RECEIVED('+pair+',100,.05,'+basis+')',100/(1-.05*t)]);
  }
  report.annualLimits=constants(s,items);
});

// Explicit discounting and Macaulay weighted mean; no closed-form annuity
// or coupon schedule from the workbook engine is reused here.
function couponValue(cash,times,yieldRate,freq,accrued){
  const pv=cash.map((amount,i)=>amount/(1+yieldRate/freq)**times[i]);
  const duration=sum(pv.map((v,i)=>v*times[i]))/sum(pv)/freq;
  return {price:sum(pv)-accrued,duration,modified:duration/(1+yieldRate/freq)};
}
for(const system of ['1900','1904'])book('actual coupon schedules, weighted duration and market price, '+system,s=>{
  const cases=[
    [4,.05,1,7,91,91,182,4],[9,.067,7,1,62,122,184,3],
  ];
  report['coupons'+system]=transitions(s,cases,([month,yieldRate,prev,next,before,after,days,count])=>{
    const dates='DATE(2024,A1,1),DATE(2026,1,1),';
    const cash=Array(count).fill(3);cash[count-1]+=100;
    const times=cash.map((_,i)=>after/days+i);
    const values=couponValue(cash,times,yieldRate,2,3*before/days);
    return {commands:[range('A1',[[month],[yieldRate],[values.price]])],items:[
      ['COUPDAYBS('+dates+'2,1)',before],['COUPDAYS('+dates+'2,1)',days],
      ['COUPDAYSNC('+dates+'2,1)',after],['COUPNUM('+dates+'2,1)',count],
      ['COUPPCD('+dates+'2,1)',serial(2024,prev,1,system)],
      ['COUPNCD('+dates+'2,1)',serial(next===1?2025:2024,next,1,system)],
      ['DURATION('+dates+'.06,A2,2,1)',values.duration],
      ['MDURATION('+dates+'.06,A2,2,1)',values.modified],
      ['PRICE('+dates+'.06,A2,100,2,1)',values.price],
      ['YIELD('+dates+'.06,A3,100,2,1)',yieldRate],
      ['YIELD('+dates+'.06,PRICE('+dates+'.06,A2,100,2,1),100,2,1)',yieldRate],
    ]};
  },(t,cases,[,yieldRate,,,before,after,days,count])=>{
    for(const [r] of cases.slice(-2)){
      const actual=read(t,r).value;
      const dirty=sum(Array.from({length:count},(_,i)=>(i===count-1?103:3)/(1+actual/2)**(i+after/days)));
      assert.ok(Math.abs(dirty-read(t,'A3').value-3*before/days)<1e-8);
      assert.ok(Math.abs(actual-yieldRate)<1e-10);
    }
  });
},system);

book('month ends, five day-count bases, payment frequencies, single-coupon settlement and rejected schedules',s=>{
  const date='DATE(2024,2,29),DATE(2026,8,31),';
  const range='DATE(2024,4,1),DATE(2026,1,1),';
  const simple='DATE(2024,7,15),DATE(2024,10,15),.06,';
  const couponNames=['COUPDAYBS','COUPDAYS','COUPDAYSNC','COUPNCD','COUPNUM','COUPPCD'];
  const items=[
    ['COUPDAYBS('+date+'2)',0],['COUPDAYBS(DATE(2023,2,28),DATE(2025,8,31),2,0)',0],
    ['COUPDAYSNC('+date+'2,0)',181],['COUPDAYSNC('+date+'2,4)',180],
    ['COUPNCD('+date+'2,1)',serial(2024,8,31)],['COUPPCD('+date+'2,1)',serial(2024,2,29)],
    ['COUPNUM('+date+'2,1)',5],['COUPDAYBS('+date+'2,1)',0],
    ['COUPDAYS('+range+'2.9,1.5)',182],['COUPDAYS('+range+'4,1)',91],['COUPDAYS('+range+'1,1)',366],
    ['COUPDAYSNC('+range+'4,1)',91],['COUPNUM('+range+'4)',7],['COUPNUM('+range+'1)',2],
    ['DURATION(DATE(2024,1,1),DATE(2029,1,1),0,.5,2,1)',5],
    ['MDURATION(DATE(2024,1,1),DATE(2029,1,1),0,.5,2,1)',4],
    ['PRICE('+simple+'.1,100,2)',103/1.025-1.5],['YIELD('+simple+'110,100,2)',(103/111.5-1)*4],
    ['YIELD('+simple+'PRICE('+simple+'.1,100,2),100,2)',.1],
    ['PRICE(DATE(2024,1,1),DATE(2026,1,1),.05,0,100,2)',110],
    ['YIELD(DATE(2024,1,1),DATE(2026,1,1),.05,110,100,2)',0],
  ];
  for(const [basis,expect] of [[90,180,90],[91,182,91],[91,180,91],[91,182.5,91],[90,180,90]].entries())
    for(const [i,name] of couponNames.slice(0,3).entries())items.push([name+'('+range+'2,'+basis+')',expect[i]]);
  for(const name of couponNames){
    for(const args of ['45000,45000,2','45000,44900,2','45000,45100,3','45000,45100,2,5','-1,45100,2'])
      items.push([name+'('+args+')',num]);
    items.push([name+'(45000,45100)',bad]);
  }
  for(const name of ['DURATION','MDURATION']){
    for(const args of ['-.02,.05,2','.02,-.05,2','.02,.05,3','.02,.05,2,-1'])
      items.push([name+'(45000,45100,'+args+')',num]);
  }
  for(const name of ['PRICE','YIELD']){
    const quote=name==='PRICE'?'.1':'97';
    for(const args of ['-.02,'+quote+',100,2','.02,-.05,100,2','.02,'+quote+',0,2','.02,'+quote+',100,3','.02,'+quote+',100,2,5'])
      items.push([name+'(45000,45100,'+args+')',num]);
  }
  items.push(['YIELD('+simple+'0,100,2)',num]);
  report.couponLimits=constants(s,items);
});

book('short and long first/last coupons, independent dirty-price schedules and yield inversions',s=>{
  const firstShort='DATE(2024,3,1),DATE(2026,1,1),DATE(2024,2,1),DATE(2024,7,1),.06,';
  const firstLong='DATE(2024,1,1),DATE(2026,9,1),DATE(2023,12,1),DATE(2024,9,1),.08,';
  const lastShort='DATE(2024,4,1),DATE(2024,5,1),DATE(2024,1,1),.06,';
  const lastLong='DATE(2024,4,1),DATE(2024,10,1),DATE(2024,1,1),.06,';
  report.odd=transitions(s,[[.04],[.08]],([r])=>{
    const p1=couponValue([2.5,3,3,103],[2/3,5/3,8/3,11/3],r,2,.5).price;
    const p2=couponValue([6,4,4,4,104],[4/3,7/3,10/3,13/3,16/3],r,2,4/6).price;
    const p3=102/(1+r/12)-1.5,p4=104.5/(1+r/2)-1.5;
    return {commands:[range('A1',[[r],[p1],[p2],[p3],[p4]])],items:[
      ['ODDFPRICE('+firstShort+'A1,100,2)',p1],['ODDFYIELD('+firstShort+'A2,100,2)',r],
      ['ODDFPRICE('+firstLong+'A1,100,2,0)',p2],['ODDFYIELD('+firstLong+'A3,100,2,0)',r],
      ['ODDLPRICE('+lastShort+'A1,100,2,4)',p3],['ODDLYIELD('+lastShort+'A4,100,2,4)',r],
      ['ODDLPRICE('+lastLong+'A1,100,2,0)',p4],['ODDLYIELD('+lastLong+'A5,100,2,0)',r],
      ['ODDFYIELD('+firstShort+'ODDFPRICE('+firstShort+'A1,100,2),100,2)',r],
      ['ODDLYIELD('+lastLong+'ODDLPRICE('+lastLong+'A1,100,2),100,2)',r],
    ]};
  });
});

book('printed odd-last inputs and independent recalculation, irregular coupon schedule errors',s=>{
  // P1 odd-last dates differ from the Microsoft examples accompanying
  // those printed numbers. Do not swap either set of date arguments.
  const printed='DATE(2008,11,11),DATE(2021,3,1),DATE(2008,10,15),';
  const actualPrice=(100+3.925*(24+137/182))/(1+.03125*(24+110/182))-3.925*27/182;
  const actualYield=((100+2.875*(24+136/180))/(84.5+2.875*26/180)-1)*2/(24+110/180);
  const items=[
    ['ODDLPRICE('+printed+'.0785,.0625,100,2,1)',actualPrice],
    ['ODDLYIELD('+printed+'.0575,84.5,100,2,0)',actualYield],
    ['ROUND(ODDLPRICE(DATE(2008,2,7),DATE(2008,6,15),DATE(2007,10,15),.0375,.0405,100,2,0),4)',99.8783],
    ['ROUND(ODDLYIELD(DATE(2008,4,20),DATE(2008,6,15),DATE(2007,12,24),.0375,99.875,100,2,0),6)',.045192],
    ['ROUND(ODDFPRICE('+printed+'DATE(2009,3,1),.0785,.0625,100,2,1),4)',113.5977],
    ['ROUND(ODDFYIELD('+printed+'DATE(2009,3,1),.0575,84.5,100,2,0),6)',.077246],
  ];
  for(const prefix of ['ODDF','ODDL']){
    const f=prefix==='ODDF';
    const dates=f?'45000,45360,44900,45100,':'45000,45360,44900,';
    const invalid=f?['45000,45360,45000,45100,','45000,45360,44900,45000,','45000,45360,44900,45360,']:
      ['45000,45360,45000,','45000,45000,44900,','45000,45360,-1,'];
    for(const suffix of ['PRICE','YIELD']){
      const name=prefix+suffix,q=suffix==='PRICE'?'.05':'97';
      for(const d of invalid)items.push([name+'('+d+'.06,'+q+',100,2)',num]);
      for(const args of ['-.06,'+q+',100,2','.06,-.01,100,2','.06,'+q+',0,2','.06,'+q+',100,3','.06,'+q+',100,2,5'])
        items.push([name+'('+dates+args+')',num]);
      if(suffix==='YIELD')items.push([name+'('+dates+'.06,0,100,2)',num]);
    }
  }
  report.oddLimits=constants(s,items);
});

book('complete spilled amortization tables recompute, shrink and recover without stale followers',s=>{
  const expression=name=>'_xlfn.MAP(_xlfn.SEQUENCE(B1),_xlfn.LAMBDA(_xlpm.k,'+name+'(A1,_xlpm.k,B1,C1,0,D1)))';
  const cases=[
    ['F1',expression('IPMT')],['G1',expression('PPMT')],['H1','PMT(A1,B1,C1,0,D1)'],
    ['I1','SUM(_xlfn.ANCHORARRAY(G1))'],
  ];
  install(s,cases.map(([r,text])=>[r,text.replaceAll('_xlpm.','')]));
  report.spill=[[.05,6,1000,0],[.08,4,600,1],[.05,6,1000,0]].map(inputs=>{
    batch(s,range('A1',[inputs]));
    const [r,n,pv,due]=inputs,plan=amortize(pv,r,n,due);
    const expected=[plan.interest[0],plan.principalPart[0],plan.payment,-pv];
    const checked=round(s,file,options,cases.map(([ref,text],i)=>[ref,text,expected[i]]),t=>{
      for(const key of ['F','G']){
        assert.equal(read(t,key+'1').formula.range,key+'1:'+key+n);
        for(let i=0;i<6;i++){
          const item=read(t,key+(i+1));
          if(i>=n){assert.equal(item.value,null);continue}
          assert.equal(item.valueKind,'number');
          const target=(key==='F'?plan.interest:plan.principalPart)[i];
          assert.ok(Math.abs(item.value-target)<1e-9,key+(i+1)+' vs independent balance');
        }
      }
    });
    return {inputs,plan,...checked};
  });
  assert.deepEqual(report.spill[0].values,report.spill[2].values);
});

// Source workbooks contain formulas without cached values. Keep the
// independent acceptance tolerances from the published example tables.
const fixtures=checkFiles.fixtures;
const sources={};
for(const [name,sheets,cell,changes] of [
  ['xlsx-18-financial-schedules.xlsx',xlsxFinanceSheets,'G2',[1000,1600,1000]],
  [securitiesFixture,xlsxSecuritiesSheets,'D2',[.065,.0575,.065]],
])test('uncached source and cross-sheet change '+name,()=>{
  const bytes=readFileSync(resolve(fixtures,name)),s=open(name,bytes,options);
  try{
    const source=[];
    for(const [caption,groups] of sheets){
      const sheetId=s.ast().workbook.sheets.find(item=>item.name===caption).id;
      for(const [,rows] of financeRows(groups))for(const {row,formula,expected,tolerance} of rows){
        const ref='C'+row;
        const item=read(s,ref,sheetId);
        assert.equal(item.formula.text.replace(/^_xlfn\./u,''),formula);
        assert.equal(item.value,null,caption+'!'+ref+' expected no cache');
        source.push({sheetId,ref,text:item.formula.text,expected,tolerance});
      }
    }
    assert.equal(source.length,cell==='G2'?127:64);
    const period=Array.from({length:20},(_,i)=>i+.5);
    const cash=period.map((_,i)=>i===19?102.875:2.875);
    const check=(t,value)=>{
      const input=read(t,cell,'workbook:sheet:4');
      assert.equal(input.value,value);
      return source.map(({sheetId,ref,text,expected,tolerance})=>{
        const actual=read(t,ref,sheetId);
        assert.equal(actual.formula.text,text);
        if(sheetId===sheet&&cell==='G2'&&ref==='C79')expected=-value/4;
        if(sheetId===sheet&&cell==='D2'&&ref==='C11'){
          expected=couponValue(cash,period,value,2,1.4375).price;
          tolerance=1e-9;
        }
        if(sheetId===sheet&&cell==='D2'&&ref==='C12')expected=value;
        if(typeof expected==='number'){
          assert.equal(actual.valueKind,'number',text);
          assert.ok(Math.abs(actual.value-expected)<=(tolerance??Math.max(Math.abs(expected)*2e-12,1e-14)),
            text+' expected '+expected+' got '+actual.value);
        }else{
          assert.equal(actual.valueKind,'error',text);
          assert.equal(actual.value,expected,text);
        }
        return actual.value;
      });
    };
    const rounds=changes.map((value,i)=>{
      if(i)s.apply({...set(cell,value),sheet:'workbook:sheet:4'});
      recalc(s);
      const values=check(s,value),outputs=[];
      for(const mode of ['incremental','full']){
        const compiled=s.compile({mode});
        if(mode==='incremental')assert.deepEqual(compiled.report.unplanned,[]);
        const t=open(name,compiled.bytes,options);
        try{
          const cached=check(t,value);
          recalc(t);
          const recalculated=check(t,value);
          assert.deepEqual(cached,recalculated);
          outputs.push({mode,sha256:sha(compiled.bytes),cached,recalculated});
        }finally{t.close()}
      }
      return {value,values,outputs};
    });
    assert.deepEqual(rounds[0].values,rounds[2].values);
    sources[name]={sha256:sha(bytes),cell,source,rounds};
  }finally{s.close()}
});

after(()=>{
  const expected='ACCRINT ACCRINTM AMORDEGRC AMORLINC COUPDAYBS COUPDAYS COUPDAYSNC COUPNCD COUPNUM COUPPCD CUMIPMT CUMPRINC DB DDB DISC DOLLARDE DOLLARFR DURATION EFFECT FV FVSCHEDULE INTRATE IPMT IRR ISPMT MDURATION MIRR NOMINAL NPER NPV ODDFPRICE ODDFYIELD ODDLPRICE ODDLYIELD PDURATION PMT PPMT PRICE PRICEDISC PRICEMAT PV RECEIVED RRI SLN SYD VDB XIRR XNPV YIELD YIELDDISC YIELDMAT'.split(' ');
  const coverage=Object.fromEntries(expected.map(name=>[name,{changedAndRestored:[],errors:[]}]));
  let states=0,formulas=0;
  for(const [group,entry] of Object.entries(report)){
    const rounds=Array.isArray(entry)?entry:[entry];
    for(const [stage,result] of rounds.entries()){
      states++;
      for(const [i,[cell,expr,expected]] of result.cases.entries()){
        formulas++;
        const evidence=coverage[exprName(expr)];
        if(!evidence)continue;
        if(typeof expected==='string')evidence.errors.push([group,cell,expected]);
        if(stage===1&&expected!==rounds[0].cases[i][2]&&result.values[i]!==rounds[0].values[i])
          evidence.changedAndRestored.push([group,cell]);
      }
    }
  }
  for(const [name,proof] of Object.entries(coverage)){
    assert.ok(proof.changedAndRestored.length,name+' input changed and restored');
    assert.ok(proof.errors.length,name+' error case');
  }
  assert.equal(Object.keys(report).length,15);
  console.log('verified',expected.length,'names',states,'states',formulas,'formula checks',2*states,'reopens');
  assert.equal(Object.keys(sources).length,2);
  if(output)writeFileSync(output,JSON.stringify({coverage,report,sources},null,2)+'\n');
});

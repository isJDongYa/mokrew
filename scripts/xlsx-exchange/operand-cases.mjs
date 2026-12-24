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
// F-series original inputs stay in the reviewed catalog. Each row supplies
// independently calculated expectations for the original and two edited calls.
import assert from 'node:assert/strict';
import {expressionFor,localFunctions} from '../xlsx-regression-contract.mjs';
import { xlsxPart } from '../xlsx-session.mjs';
const { xlsxFunctionInventory } = await xlsxPart('spreadsheet/functionInventory.js');

const inventory=localFunctions(xlsxFunctionInventory).filter(x=>(x.introduced??0)<=4);
assert.equal(inventory.length,514);
export const cases=[];
function add(number,original,a,first,b,second){
  const item=inventory[number-1];
  const expression=expressionFor(item,'原始');
  const call=expression.slice(0,expression.indexOf('('));
  assert.equal(call.replace(/^_xlfn\./u,''),item.name);
  const calls=[expression,call+'('+a+')',call+'('+b+')'];
  assert.equal(new Set(calls).size,3,item.name);
  cases.push({id:'F'+String(number).padStart(3,'0'),name:item.name,cell:'P'+(5+5*number),
    expressions:calls,values:[original,first,second]});
}
function unary(n,x,a,b,fn){add(n,fn(x),a,fn(a),b,fn(b));}
const {PI}=Math;
unary(1,0,-7,7,Math.abs);
unary(4,0,-1,1,Math.acos);
unary(5,1,2,1.5,Math.acosh);
unary(6,1,-1,0,v=>Math.atan2(1,v));
unary(7,2,-2,3,v=>Math.atanh(1/v));
add(13,true,'FALSE',false,'TRUE,FALSE',false);
add(14,14,'"IV"',4,'"MMXXVI"',2026);
add(17,'AB12','"Ｚ９a中"','Z9a中','"８Ａb１"','8Ab1');
unary(18,0,-1,1,Math.asin);
unary(19,1,-1,0,Math.asinh);
unary(20,0,-1,1,Math.atan);
add(21,PI/4,'-1,1',3*PI/4,'0,1',PI/2);
unary(22,0,-0.5,0.5,Math.atanh);
const mean=xs=>xs.reduce((a,b)=>a+b)/xs.length;
const sumSq=xs=>xs.map(x=>(x-mean(xs))**2).reduce((a,b)=>a+b);
function series(n,rest,first,fn){
  const [x,a,b]=first,values=y=>[y,...rest];
  add(n,fn(values(x)),values(a).join(','),fn(values(a)),values(b).join(','),fn(values(b)));
}
series(23,[1.4,6.9,-4.5],[-3.5,0,4],xs=>mean(xs.map(x=>Math.abs(x-mean(xs)))));
add(24,7,'-8,8',0,'0,8',4);
add(25,3,'2,"-2"',0,'2,"8"',5);
add(29,'1010','0,2','0','16,2','10000');
add(36,0.75,'0,1,2',0,'1,1,2',1);
add(37,1-Math.SQRT1_2,'0,1,2','#NUM!','0.75,1,2',0.5);
add(38,7,1000,8,1111111111,-1);
add(39,'1',10000,'10',1111111111,'FFFFFFFFFF');
add(40,'1',1000,'10',1111111111,'7777777777');
add(41,0.5,'0,2,0.5,FALSE',0.25,'2,2,0.5,FALSE',0.25);
add(42,0.5,'1,0.5,1,1',0.5,'3,0.5,1,1',0.375);
add(43,1,'1,0.5,0.5',0,'4,0.5,0.5',2);
add(44,0.828125,'0,10,0.5,TRUE',1/1024,'10,10,0.5,TRUE',1);
add(45,2,'0,3',0,'281474976710655,3',3);
add(46,12,'0,2',0,'65535,2',262140);
add(47,7,'0,3',3,'281474976710655,3',281474976710655);
add(48,3,'0,2',0,'65535,2',16383);
add(49,5,'0,3',3,'281474976710655,3',281474976710652);
add(53,3,'0,1',0,'5.25,1',6);
add(54,3,'-2.5,1',-2,'0,1',0);
add(60,0,'1,2,TRUE',1-Math.exp(-0.5),'2,2,TRUE',1-Math.exp(-1));
add(66,8,'1,5,8',5,'2,5,9',9);
add(69,'ABC','"A"&CHAR(1)&"B"','AB','"甲"&CHAR(31)&"乙"','甲乙');
add(73,6,'5,5',1,'8,5',56);
add(75,'0','-1,0','-1','3,0','3');
add(77,'text','"a""b"','a"b','"文 12"','文 12');
add(81,1000,'-2,"km","m"',-2000,'1,"cm","m"',0.01);
unary(83,0,-1,1,Math.cos);
unary(84,0,-2,1,Math.cosh);
add(85,1,'PI()/3',1/Math.sqrt(3),'PI()/6',Math.sqrt(3));
unary(86,1,-1,2,x=>1/Math.tanh(x));
add(87,5,'"abc",2,3,4,5',4,'"abc",2,3,4,5,6',5);
add(88,5,'FALSE,2,3,4',4,'FALSE,2,3,4,5,6',6);
add(102,1,'PI()/6',2,'PI()/4',Math.SQRT2);
unary(103,1,-1,2,x=>1/Math.sinh(x));
add(106,61,'1900,2,28',59,'1900,3,2',62);
add(107,2,'DATE(2001,1,2),DATE(2003,1,1),"Y"',1,'DATE(2000,1,1),DATE(2003,1,1),"Y"',3);
add(110,18,1,1,61,1);
add(111,7,'DATE(2026,1,1),DATE(2026,1,1)',0,'DATE(2025,12,31),DATE(2026,1,1)',-1);
add(114,'ＡＢ１２','"Ａa9中"','Ａａ９中','"１２bZ"','１２ｂＺ');
add(118,'10111',0,'0',-1,'1111111111');
add(119,'17',0,'0',-1,'FFFFFFFFFF');
add(120,'27',0,'0',-1,'7777777777');
add(121,10,'"0",2',0,'"10000",2',16);
unary(122,8.5,0,-1,x=>x*180/PI);
add(123,1,-1,0,1,0);
series(124,[8.2,9.2],[5.6,0,-2],sumSq);
add(129,'￥1,234.57',-1.25,'￥-1.25',0,'￥0.00');
add(130,1.3125,'0,32',0,'-1.16,32',-1.5);
add(131,1.02,'0,16',0,'-1.5,16',-1.08);
add(141,38898,'DATE(2006,1,31),1',38776,'DATE(2006,1,31),0',38748);
add(144,45351,'DATE(2024,2,1),-1',45322,'DATE(2024,2,1),1',45382);
add(150,2,-1.5,-2,0,0);
add(151,true,'"a","A"',false,'"甲","甲"',true);
unary(152,0,-1,1,Math.exp);
add(155,10*Math.exp(-2),'0,10,FALSE',10,'0.1,10,FALSE',10/Math.E);
add(161,1,1,1,5,120);
add(162,1,1,1,6,48);
unary(171,-0.43,0,0.5,Math.atanh);
unary(172,-0.43,0,0.5,Math.tanh);
add(173,'1,234,567.00',-1234.56,'-1,234.56',0,'0.00');
add(174,2,'0,1',0,'3.75,1',3);
add(186,-40,'0,2,-40,100',-20,'0,2,-50,100',0);
add(194,Math.log(24),1,0,4,Math.log(6));
add(196,5,0,0,90,90);
series(197,[5.3,2.9],[10.5,1,3],xs=>Math.cbrt(xs.reduce((a,b)=>a*b)));
add(198,0,0,1,0.5,1);
series(202,[5.8,8.3,7],[4.6,1,3],xs=>1/mean(xs.map(x=>1/x)));
add(203,'10','"10"','10000','"FFFFFFFFFF"','1111111111');
add(204,254,'"10"',16,'"FFFFFFFFFF"',-1);
add(205,'2','"10"','20','"FFFFFFFFFF"','7777777777');
add(207,0,0.5,12,'23/24',23);
add(212,0,'0,,9',9,'0,,7',7);
add(215,2,'TRUE,1,TRUE,2',1,'FALSE,1,TRUE,3',3);
add(216,5,'"-5+12i"',13,'"8-15i"',17);
add(217,-1,'"4+3j"',3,'"2-7j"',-7);
add(218,Math.atan2(4,13),'"1+i"',PI/4,'"-1+i"',3*PI/4);
add(219,'-1+4j','"2+3j"','2-3j','"-4-5j"','-4+5j');
add(225,'2.26470588235294-0.558823529411765i','"5+3i","5+3i"','1','"10+6i","5+3i"','2');
add(232,3,'"-1+4i"',-1,'"0-4i"',0);
add(238,'8+i','"5+3i","5+3i"','0','"5+2i","5+3i"','-i');
add(239,'3+4i','"-1-4i"','-1-4i','"2+i"','2+i');
unary(244,8.9,-0.5,0,Math.floor);
add(252,true,-1.9,false,0,true);
add(254,false,'TRUE',true,'"TRUE"',false);
add(256,true,'"123"',false,'FALSE',true);
add(257,false,123,true,'TRUE',false);
add(259,false,-1.9,true,0,false);
add(261,2,'DATE(2026,1,4)',1,'DATE(2026,12,31)',53);
add(262,-60,'0,0,4,1200',0,'0.05,0,4,600',-30);
add(264,false,'"123"',true,'FALSE',false);
add(268,5,0,0,90,90);
add(269,'ab','"中A文",2','中A','"a""bc",2','a"');
add(270,'中','"AＢ",2','A ','"文A",2','文');
add(271,0,'"中a"',2,'"a""b"',3);
add(272,3,'"ＢA文"',5,'"ab"',2);
unary(275,86,1,0.5,Math.log);
unary(276,10,1,100,Math.log10);
unary(277,10,1,100,Math.log10);
add(284,'abcd123#$%^','"ＡBC中"','ａbc中','"A""Z"','a"z');
add(293,15,'-20,20',0,'0,20',10);
add(294,'cd','"12甲乙",3,2','甲乙','"ab""x",3,2','"x');
add(295,'中','"B文D",2,2','文','"A12文",2,2','12');
add(299,0,'1/1440',1,'59/1440',59);
add(303,1,'-4,2',0,'-1,2',1);
add(304,1,'0,9,5,1,9,5,6,6',9,'5,9,5,1,9,5,6,6',5);
add(307,2,1,1,61,3);
add(308,9,'0,3',0,'11,3',12);
add(309,1,0,1,4,1);
add(311,10.5,'TRUE',1,'"10.5"',0);
add(315,22,'DATE(2006,1,2),DATE(2006,1,2)',1,'DATE(2006,1,1),DATE(2006,1,1)',0);
add(318,0.5,'-1,0,1,TRUE',0.15865525393145707,'1,0,1,TRUE',0.8413447460685429);
add(320,0.5,'-1,TRUE',0.15865525393145707,'1,TRUE',0.8413447460685429);
add(324,0.06680720126885807,0,0.5,1,0.8413447460685429);
add(326,false,'5>5',true,'6>5',false);
add(332,'110111','"10"','1000','"7777777777"','1111111111');
add(333,55,'"10"',8,'"7777777777"',-1);
add(334,'00007','"10",5','00008','"20",5','00010');
add(335,3,-2,-3,0,1);
add(341,true,'FALSE',false,'FALSE,TRUE',true);
add(351,720,'5,5',120,'7,5',2520);
add(357,-250,'0,4,400',-100,'0,4,-400',100);
add(360,8,'-2,3',-8,'0,3',0);
add(366,1,-2,-2,0,0);
add(368,-40,'0,2,-40,100',-20,'0,2,-50,100',0);
add(372,2,'-5,2',-2,'0,2',0);
unary(373,45,0,-90,x=>x*PI/180);
add(384,'abXYghijk','"12甲乙",3,4,"XY"','12XY','"abcd",3,4,"""Q"','ab"Q');
add(385,'nA','"文B",1,2,"n"','nB','"AB文",1,2,"n"','n文');
add(386,'','"ABC",2','ABCABC','"中""",2','中"中"');
add(388,'ef','"中A文",2','A文','"abc""",2','c"');
add(389,'中B','"x文A",3','文A','"中bcd",3','bcd');
add(391,'MMXIII',4,'IV',3999,'MMMCMXCIX');
add(392,2.2,'-2.15,1',-2.2,'0,1',0);
add(394,3,'-3.8,0',-3,'0,0',0);
add(395,4,'-3.2,0',-4,'0,0',0);
unary(403,0,-1,0.5,x=>1/Math.cos(x));
unary(404,0,-1,0.5,x=>1/Math.cosh(x));
add(405,0,'1/86400',1,'59/86400',59);
unary(411,0,-2,2,Math.sign);
unary(412,0,-1,1,Math.sin);
unary(413,1,-1,0,Math.sinh);
add(416,2250,'7500,7500,10',0,'10000,7500,10',250);
unary(421,2,0,9,Math.sqrt);
unary(422,1,0,4,x=>Math.sqrt(x*PI));
add(423,4/3,'40,40,1.5',0,'37,40,1.5',-2);
for(const n of [424,427,428,429]){
  series(n,[134,143,173,112,109],[123,0,-100],xs=>Math.sqrt(sumSq(xs)/(n<428?5:6)));
}
add(431,'xxbcxxxxxxbcxx','"aba","a","xx"','xxbxx','"中a""","a","xx"','中xx"');
add(434,7,'-4,4',0,'0,4',4);
unary(438,2,0,-3,x=>x*x);
add(442,'Two','1,1,"One",2,"Two","Other"','One','3,1,"One",2,"Two","Other"','Other');
add(443,225000/55,'7500,7500,10,1',0,'13000,7500,10,1',1000);
add(444,'','"123"','123','TRUE','');
unary(452,0,-1,1,Math.tan);
unary(453,0,-1,1,Math.tanh);
add(458,'12.5%','0.5,"0.0%"','50.0%','0.5,"0.00"','0.50');
add(463,0,'23,59,59',86399/86400,'24,0,0',0);
add(464,1322/1440,'"00:00"',0,'"23:59"',1439/1440);
add(471,'abc def','"  甲   乙  "','甲 乙','"  a""b  "','a"b');
add(477,16,'"123"',2,'TRUE',4);
add(481,'ABCD123#$%^','"ａbc中"','ＡBC中','"a""z"','A"Z');
add(483,1000,'"-2.5"',-2.5,'"0"',0);
for(const n of [485,488,489,490]){
  series(n,[1220,1323,1254,1302],[1202,0,-100],xs=>sumSq(xs)/(n<489?4:5));
}
add(494,4,'DATE(2006,2,4)',7,'DATE(2006,2,5)',1);
add(495,1,'DATE(2006,1,8),1',2,'DATE(2006,12,31),1',53);
add(499,38718,'DATE(2006,1,1),1',38719,'DATE(2006,1,1),-1',38716);
add(507,true,'FALSE,FALSE',false,'FALSE,TRUE',true);
add(508,1982,1,1900,36526,2000);
add(509,0.5,'DATE(2006,1,1),DATE(2006,4,1)',0.25,'DATE(2006,1,1),DATE(2007,1,1)',1);

// Second set of scalar cases. The expectations below are independent of
// the workbook evaluator. All quoted strings are literal spreadsheet input.
add(3,100/6,'DATE(2006,3,1),DATE(2006,9,1),0.1',50,'DATE(2005,5,1),DATE(2006,5,1),0.1',100);
const chi4=x=>Math.exp(-x/2)*(1+x/2);
add(58,chi4(3.5),'0,4',1,'2,4',chi4(2));
add(70,97,'"Z"',90,'""','#VALUE!');
add(76,'Harbor registry','"中","""","A"','中"A','"a","","b"','ab');
add(93,180,'DATE(2007,5,15),DATE(2008,11,15),4',90,'DATE(2007,11,16),DATE(2008,11,15),1',360);
for(const [n,initial,a,b] of [[95,45535,45716,45900],[96,5,4,3],[97,45351,45535,45716]]){
  add(n,initial,'DATE(2024,9,1),DATE(2026,8,31),2,1',a,'DATE(2025,3,1),DATE(2026,8,31),2,1',b);
}
add(101,4,'1,0.5,0.75',1,'2,0.5,0.75',1);
add(112,1198,'DATE(2003,2,3),DATE(2005,5,31)',838,'DATE(2005,5,30),DATE(2005,5,31)',0);
const declining=(cost,period)=>{
  const start=cost*(0.8**(period-1));
  return Math.min(start*0.2,start-300);
};
add(117,declining(2400,10),'4800,300,10,10',declining(4800,10),'9600,300,10,10',declining(9600,10));
add(143,'a%20b','"A+B"','A%2BB','"中"','%E4%B8%AD');
add(168,4,'"""","中""文"',2,'"A","abc"','#VALUE!');
add(169,3,'"B","文AＢB"',6,'"x","字x"',3);
const gamma9=x=>{
  let p=1,term=1;
  for(let k=1;k<9;k++){term*=x/(2*k);p+=term;}
  return 1-p*Math.exp(-x/2);
};
add(191,gamma9(10),'0,9,2,TRUE',0,'18,9,2,TRUE',gamma9(18));
add(193,Math.log(105*Math.sqrt(PI)/16),1,0,5,Math.log(24));
add(211,8*220/4845,'0,4,8,20',495/4845,'4,4,8,20',70/4845);
add(231,'13+4i','"-2+5i"','-2+5i','"3-7j"','3-7j');
function moment(xs,p){
  const avg=mean(xs),sd=Math.sqrt(sumSq(xs)/(xs.length-1));
  return xs.reduce((a,x)=>a+((x-avg)/sd)**p,0);
}
series(265,[12.4,19.4,23.2],[10.5,0,13],xs=>10/3*moment(xs,4)-13.5);
add(273,12,'t,5,t*3',15,'t,5,t+3',8);
add(314,5005/65536,'0,10,0.5',1/1024,'1,10,0.5',10/2048);
const q=0.6744897501960817, z=1.2815515655446004;
add(319,3,'0.25,3,2',3-2*q,'0.75,3,2',3+2*q);
add(321,0,'0.1',-z,'0.9',z);
add(322,0.908788780274132,'40,40,1.5,TRUE',0.5,'38,40,1.5,TRUE',0.09121121972586788);
add(323,42.0000020095662,'0.5,40,1.5',40,'0.75,40,1.5',40+1.5*q);
add(325,-1.1263911290388007,0.25,-q,0.75,q);
add(330,'壹仟贰佰叁拾肆','8,2','捌','101,2','壹佰零壹');
add(331,1234.56,'"-1.020,5",",","."',-1020.5,'"12,5%",",","."',0.125);
add(342,1,'0.21,10,11',0.5,'0.01,10,11',Math.log(1.1)/Math.log(1.01));
add(347,0.5,'0,4',0,'5,4',1.25);
add(358,18.5*Math.exp(-5),'0,5,TRUE',Math.exp(-5),'1,5,TRUE',6*Math.exp(-5));
add(393,2,'-2.5,0',-2,'3.5,0',4);
add(398,0.1,'2,10,11',Math.sqrt(1.1)-1,'3,10,11',Math.cbrt(1.1)-1);
add(401,4,'"~?","a?b"',2,'"xy","ABC"','#VALUE!');
add(402,3,'"b","文AＢB"',6,'"X","字x"',3);
series(414,[4,5,2,3,4,5,6,4,7],[3,0,8],xs=>10*moment(xs,3)/72);
add(432,'a-b','"a""b","""","-"','a-b','"abc","x","?"','abc');
add(459,'丙','"一""二","""",-1','二','"甲乙","::",-1','#N/A');
add(460,'甲::乙','"一""二","""",1','一','"甲乙","::",2','#N/A');
add(461,'North / Gate','"-",TRUE,"东","","门"','东-门','"""",TRUE,"A","","q"','A"q');
add(478,'中',65,'A',0,'#VALUE!');
add(479,20013,'"A"',65,'""','#VALUE!');
add(482,'$1,234.57',-1.25,'($1.25)',0,'$0.00');
add(484,'8',-2,'-2',0,'0');
add(491,12.96,'240,0,5,4,5',25.92,'0,0,5,4,5',0);
const weibull=x=>-Math.expm1(-((x/100)**20));
add(496,weibull(105),'0,20,100,TRUE',0,'100,20,100,TRUE',weibull(100));
add(500,38718,'DATE(2006,1,2),1',38720,'DATE(2006,1,9),-1',38723);
cases.sort((a,b)=>a.id.localeCompare(b.id));

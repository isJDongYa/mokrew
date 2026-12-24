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
// Both the thumbnail and the native drawing use this 520 by 720 design
// space. Text is emitted as editable Word paragraphs, separate from artwork.
export type CoverPaint={x:number;y:number;w:number;h:number;color:string;shape:'rect'|'ellipse'|'triangle'|'roundRect'};
export type CoverLine={x:number;y:number;size:number;text:string;color:string;vertical?:boolean};
type Design={id:string;name:string;category:string;art:CoverPaint[];lines:CoverLine[]};
const area=(x:number,y:number,w:number,h:number,color:string,shape:CoverPaint['shape']='rect'):CoverPaint=>({x,y,w,h,color,shape});
const line=(x:number,y:number,size:number,text:string,color:string,vertical=false):CoverLine=>({x,y,size,text,color,vertical});
const series=(n:number,paint:(i:number)=>CoverPaint)=>Array.from({length:n},(_,i)=>paint(i));
const report='文档标题',resume='个人简历',byline='作者姓名',sub='项目说明',person='姓名',role='求职方向';
const ink='183653',blue='2368A5',sky='70BBE0',gold='FFD058',rose='BE2764';
const warm=['A52940','DC4851','FF8A51','F0543D','FFC04A','EAB640','E35254'] as const;
export const coverDesigns:readonly Design[]=[
  {id:'lattice',name:'晶格型',category:'商务',art:[
    area(0,0,520,155,'86223A'),
    ...series(50,i=>{
      const x=i%10,y=Math.floor(i/10);
      const step=[5,11,6,2,0,6,11,7,2,4][x]??0;
      return area(x*52+2,2+y*52+y*step,48,48,warm[(x*3+y*5)%warm.length]??warm[0]);
    }),
    area(28,360,78,6,'D23E44'),
  ],lines:[line(28,390,40,report,'65283A'),line(30,470,19,sub,'98405B'),line(30,585,16,byline,ink)]},
  {id:'checks',name:'格纹型',category:'商务',art:[
    area(0,0,520,278,'E1F6FA'),area(0,0,130,140,'C0E9F4'),area(390,140,130,138,'C0E9F4'),
    ...series(12,i=>area(i*43,0,2,278,'91D4E6')),...series(7,i=>area(0,i*42,520,2,'91D4E6')),
    area(26,260,110,32,'178DAE'),area(26,615,468,2,'79BFDB'),
  ],lines:[line(26,335,39,report,'125976'),line(28,425,19,sub,'328197'),line(28,560,16,byline,ink)]},
  {id:'sunrise',name:'自然型',category:'商务',art:[
    area(0,0,520,350,'FFDC78'),area(0,0,520,116,'FFE89D'),area(306,54,142,142,'FFF9D4','ellipse'),
    area(160,165,360,185,'F9C350','triangle'),area(0,100,274,250,'EFB443','triangle'),
    area(34,202,285,148,'D99026','triangle'),area(0,352,520,6,'F0B041'),
  ],lines:[line(33,387,36,report,'573B1C'),line(34,470,17,sub,'976021'),line(34,586,16,byline,'75461F')]},
  {id:'blocks',name:'色块型',category:'商务',art:[
    area(0,0,520,250,'235B97'),area(300,0,220,250,'448DCA'),area(0,200,198,78,'64BBDC'),
    area(198,200,102,78,'B6E9E9'),area(36,526,438,2,'5C9FC6'),
  ],lines:[line(36,335,40,report,blue),line(36,426,17,sub,'317392'),line(36,554,16,byline,ink)]},
  {id:'standard',name:'标准型',category:'商务',art:[
    area(0,0,520,8,rose),area(32,58,35,35,rose),area(73,58,14,35,'E57F9C'),
    area(32,182,454,2,'ECA3BC'),area(32,538,454,2,'ECA3BC'),
    ...series(6,i=>area(310+32*i,674-i*10,20,34+i*10,i%2?rose:'F2AFC7')),
  ],lines:[line(32,245,39,report,rose),line(34,331,18,sub,'85335F'),line(34,474,16,byline,ink)]},
  {id:'minimal',name:'简约型',category:'简历',art:[
    area(0,0,520,34,blue),area(0,686,520,34,blue),area(0,34,520,5,sky),area(0,681,520,5,sky),
    area(55,206,88,6,blue),area(55,358,260,2,'9DCFEA'),
  ],lines:[line(55,237,43,resume,blue),line(55,402,23,person,ink),line(55,463,16,role,blue)]},
  {id:'monochrome',name:'黑白型',category:'简历',art:[
    area(0,0,12,720,'101519'),area(150,35,2,650,'21252C'),area(184,246,284,4,'14191C'),
    area(185,516,276,122,'F1F2F4'),...series(3,i=>area(209,546+22*i,180-i*35,3,'B9BFC3')),
  ],lines:[line(36,76,46,resume,'14191C',true),line(188,157,28,person,'14191C'),line(188,288,17,role,'343637')]},
  {id:'note',name:'设计型',category:'简历',art:[
    area(0,0,520,720,'3874B2'),...series(5,i=>area(40+i*43,44+i*32,18+i*4,18+i*4,gold)),
    area(90,246,370,322,'275288'),area(78,234,370,322,'FFE47B'),area(201,218,122,29,'FFEFB8'),
    area(111,352,292,3,'DEB450'),area(110,381,292,2,'EDC865'),area(110,452,292,2,'EDC865'),
  ],lines:[line(112,274,36,resume,'1C3A57'),line(112,399,20,person,ink),line(112,470,16,role,'39536D')]},
];

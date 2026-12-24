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
// A table thumbnail and the Word compiler use the same logical cell colors.
export const tablePatterns=[
  'outline','rules','column','columns','header','bands','stripes','matrix',
  'light','lightBands','lightColumn','ledger',
] as const;
type Pattern=(typeof tablePatterns)[number];
export type TablePaint={pattern:Pattern;accent:string};
type Template=TablePaint & {id:string;title:string;category:string;cells:string[][]};
export const tableTemplates:readonly Template[]=[
  {id:'schedule',title:'活动流程表',category:'活动策划',pattern:'bands',accent:'#387F9D',cells:[
    ['时间','事项','负责人','地点'],['09:00','签到','','接待处'],['09:30','主题分享','','报告厅'],['10:30','分组交流','','会议室']]},
  {id:'campaign',title:'渠道计划表',category:'营销策划',pattern:'matrix',accent:'#8654A0',cells:[
    ['渠道','内容','发布日期','状态'],['网站','活动介绍','','拟稿'],['简报','报名提醒','','待审'],['线下','活动海报','','待印']]},
  {id:'minutes',title:'会议纪要',category:'计划总结',pattern:'lightColumn',accent:'#246E5F',cells:[
    ['会议主题','时间','记录人'],['议题一','',''],['议题二','',''],['后续工作','期限','负责人']]},
  {id:'expenses',title:'费用明细表',category:'财务管理',pattern:'ledger',accent:'#3F679B',cells:[
    ['项目','预算（元）','支出（元）','凭证编号'],['交通','','',''],['材料','','',''],['场地','','',''],['合计','','','']]},
  {id:'startup',title:'项目里程碑',category:'创业计划书',pattern:'stripes',accent:'#926124',cells:[
    ['阶段','交付目标','计划时间','负责人'],['调研','需求清单','',''],['验证','可用原型','',''],['试点','试用反馈','','']]},
  {id:'stock',title:'物资登记表',category:'其他',pattern:'lightBands',accent:'#9C4752',cells:[
    ['物资名称','单位','数量','备注'],['记录本','本','',''],['水性笔','支','',''],['文件夹','个','','']]},
];

export function resolveTableDesign(rows:number,columns:number,design?:TablePaint,contentTemplate?:string){
  if(contentTemplate!==undefined){
    const template=tableTemplates.find(t=>t.id===contentTemplate);
    if(!template||design!==undefined||template.cells.length!==rows||template.cells.some(row=>row.length!==columns))
      throw new Error('请选择与内容模板一致的表格行列数。');
    return template;
  }
  if(design===undefined)return;
  if(!design||!tablePatterns.includes(design.pattern)||typeof design.accent!=='string'||!/^#[0-9a-f]{6}$/i.test(design.accent))
    throw new Error('请选择有效的表格图案和颜色。');
  return {pattern:design.pattern,accent:design.accent.toUpperCase(),cells:undefined};
}

export function tablePaint({accent,pattern}:TablePaint){
  const rgb=[1,3,5].map(i=>parseInt(accent.slice(i,i+2),16));
  const fade=(strength:number)=>'#'+rgb.map(n=>Math.round(255-(255-n)*strength).toString(16).padStart(2,'0')).join('').toUpperCase();
  const dark=rgb.reduce((sum,n,i)=>sum+(i === 0 ? .2126 : i === 1 ? .7152 : .0722)*(n/255<=.04045?n/3294.6:((n/255+.055)/1.055)**2.4),0)<.18;
  const tint=fade(.17),pale=fade(.07);
  const rows=pattern!=='columns',columns=!['rules','header','light','ledger'].includes(pattern);
  const edge=pattern==='matrix'?'#FFFFFF':fade(.58);
  const cell=(row:number,column:number)=>{
    const solid=(!row&&['header','bands','stripes','matrix','ledger'].includes(pattern))||
      (!column&&['column','matrix'].includes(pattern));
    const band=row%2&&['bands','matrix','lightBands','ledger'].includes(pattern)||
      column%2&&['stripes','columns'].includes(pattern);
    const title=!row&&pattern.startsWith('light')||!column&&pattern==='lightColumn';
    return {fill:solid?accent:title?fade(.3):band?tint:pattern==='matrix'?pale:'#FFFFFF',
      color:solid&&dark?'#FFFFFF':!solid&&dark&&(!row||title)?accent:'#18202B',bold:!row||solid||title};
  };
  return {edge,rows,columns,cell};
}

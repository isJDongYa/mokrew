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
import { optionalField } from '@mokrew/contracts/field-values';
// Native animation identifiers are scoped to their presetClass. Motion is
// expressed relative to the shape's own bounds, in degrees and unit opacity.
// Each track has evenly spaced keyframes. Missing tracks keep the source style.
export type PptxEffectTrack = 'x'|'y'|'scaleX'|'scaleY'|'rotate'|'opacity'|'stageY';
export type PptxEffectTracks = Partial<Record<PptxEffectTrack, readonly number[]>>;
export interface PptxEffectPreset {
  readonly presetId: number;
  readonly presetClass: 'entr'|'exit'|'emph';
  readonly presetSubtype?: number;
  readonly key: string;
  readonly label: string;
  readonly group: 0|1|2|3;
  readonly filter?: string;
  readonly tracks?: PptxEffectTracks;
  readonly textOnly?: boolean;
  readonly colorAttribute?: string;
  readonly style?: readonly [string,string];
  readonly tint?: readonly [number,number,number];
}
type Recipe = Pick<PptxEffectPreset,'filter'|'tracks'|'presetSubtype'|'textOnly'>;
type Reveal = [number,string,string,string,Recipe?];
const clip = (filter:string,presetSubtype?:number):Recipe => ({filter,...optionalField('presetSubtype', presetSubtype)});
const move = (tracks:PptxEffectTracks,textOnly=false):Recipe => ({tracks,textOnly});
const scale = (...values:number[]) => ({scaleX:values,scaleY:values});
const fade=[0,1];
const basic:Reveal[]=[
  [3,'blinds','百叶窗','百叶窗',clip('blinds(horizontal)',5)],
  [22,'wipe','擦除','擦除',clip('wipe(up)',4)],
  [1,'appear','出现','消失'],
  [2,'fly-in','飞入','飞出',{presetSubtype:4}],
  [4,'box','盒状','盒状',clip('box(out)',32)],
  [7,'crawl-in','缓慢进入','缓慢移出',{presetSubtype:4}],
  [18,'strips','阶梯状','阶梯状',clip('strips(downRight)',12)],
  [8,'diamond','菱形','菱形',clip('diamond(out)',32)],
  [21,'wheel','轮子','轮子',clip('wheel(4)',4)],
  [16,'split','劈裂','劈裂',clip('split(verticalOut)',37)],
  [5,'checkerboard','棋盘','棋盘',clip('checkerboard(across)',5)],
  [12,'peek-in','切入','切出',clip('slide(fromBottom)',4)],
  [11,'flash-once','闪烁一次','闪烁一次',move({opacity:[0,1,1,1,0]})],
  [20,'wedge','扇形展开','扇形展开',clip('wedge')],
  [13,'plus','十字形扩展','十字形收缩',clip('plus(out)',32)],
  [14,'random-bars','随机线条','随机线条',clip('randombar(horizontal)',5)],
  [24,'random-effects','随机效果','随机效果',clip('random')],
  [9,'dissolve-in','向内溶解','向外溶解',clip('dissolve')],
  [6,'circle','圆形扩展','圆形收缩',clip('circle(out)',32)],
];
const subtle:Reveal[]=[
  [10,'fade','渐变','渐变',clip('fade')],
  [45,'faded-swivel','渐变式回旋','渐变式回旋',move({opacity:fade,scaleX:[0,1,-.7,1]})],
  [53,'faded-zoom','渐变式缩放','渐变式缩放',move({opacity:fade,...scale(.35,1)})],
  [55,'expand','展开','收缩',move({scaleX:[.2,1],opacity:fade})],
];
const moderate:Reveal[]=[
  [31,'grow-and-turn','翻转式放大','收缩并旋转',move({...scale(0,1),rotate:[-90,0]})],
  [19,'swivel','回旋','回旋',move({scaleX:[0,1,0,-1,0,1]})],
  [29,'ease-in','渐入','渐出',move({x:[-.55,-.18,-.04,0],opacity:fade})],
  [42,'ascend','上升','下降',move({y:[.4,0],opacity:fade})],
  [17,'stretch','伸展','伸缩',move({scaleY:fade,y:[.5,0]})],
  [37,'rise-up','升起','下沉',move({stageY:[1,-.06,0]})],
  [23,'zoom','缩放','缩放',move(scale(0,1))],
  [47,'descend','下降','上升',move({y:[-.4,0],opacity:fade})],
  [50,'zip','压缩','层叠',move({scaleX:[3,.8,1],opacity:fade})],
  [27,'color-reveal','颜色打字机','颜色打字机',move({opacity:fade},true)],
  [40,'unfold','展开','展开',move({scaleY:[0,.65,1],scaleX:[.28,.28,1],x:[-.36,-.36,0]})],
  [43,'center-revolve','中心旋转','中心旋转',move({scaleX:[0,-1,1],rotate:[180,0]})],
];
const exciting:Reveal[]=[
  [26,'bounce','弹跳','弹跳',move({stageY:[-1,0,-.3,0,-.09,0],scaleY:[1,.84,1,.93,1,1]})],
  [51,'stretchy','放大','放大',move({...scale(0,1.25,.91,1.06,1)})],
  [25,'boomerang','飞旋','飞旋',move({x:[-1,.5,.65,0],y:[-.6,-.9,-.45,0],rotate:[-360,0],opacity:fade})],
  [30,'float','浮动','浮动',move({x:[-.15,.15,-.1,0],y:[1,.7,.3,0],rotate:[-15,10,-5,0],opacity:fade})],
  [34,'light-speed','光速','光速',move({x:[-1,.1,0],scaleX:[2.2,.7,1],opacity:fade})],
  [54,'glide','滑翔','滑翔',move({x:[-1,0],y:[-.5,0],rotate:[-25,0],opacity:fade})],
  [41,'whip','挥鞭式','挥鞭式',move({rotate:[-80,15,-5,0],x:[-.8,.13,0],opacity:fade},true)],
  [38,'swish','挥舞','挥舞',move({x:[.8,-.12,0],y:[-.4,.1,0],rotate:[35,-5,0],opacity:fade})],
  [56,'flip','空翻','空翻',move({scaleY:[0,-1,0,1],rotate:[-180,0]})],
  [15,'spiral-in','螺旋飞入','螺旋飞出',move({rotate:[-540,0],...scale(0,1),y:[1,0]})],
  [52,'arc-up','曲线向上','向下曲线',move({x:[-.75,-.7,-.58,-.3,0],y:[1,.6,.3,.08,0],opacity:fade})],
  [48,'sling','投掷','投掷',move({x:[-.9,.2,0],y:[-.35,.1,0],rotate:[-180,35,0],opacity:fade})],
  [35,'pinwheel','玩具风车','玩具风车',move({rotate:[-720,0],scaleY:[0,1],scaleX:[0,.75,1]})],
  [39,'thin-line','线形','线形',move({scaleX:[0,1,1],scaleY:[.035,.035,1]})],
  [49,'spinner','旋转','旋转',move({rotate:[360,0],opacity:fade})],
  [58,'fold','折叠','折叠',move({scaleY:[0,1],y:[-.5,0],scaleX:[.5,1]})],
  [28,'credits','字幕式','字幕式',move({stageY:[1,-1]})],
];
type Emphasis = [number,string,string,Partial<PptxEffectPreset>];
const font={textOnly:true};
const emphasis:Emphasis[][]=[
  [
    [6,'grow-shrink','放大/缩小',{tracks:scale(1,1.5)}],
    [1,'change-fill-color','更改填充颜色',{colorAttribute:'fillcolor'}],
    [7,'change-line-color','更改线条颜色',{colorAttribute:'stroke.color'}],
    [4,'change-font-size','更改字号',{...font,style:['style.fontSize','150%']}],
    [2,'change-font','更改字体',{...font,style:['style.fontFamily','Georgia']}],
    [3,'change-font-color','更改字体颜色',{...font,colorAttribute:'style.color'}],
    [5,'change-font-style','更改字形',{...font,style:['style.fontStyle','italic']}],
    [9,'transparency','透明',{tracks:{opacity:[1,.5]}}],
    [8,'spin','陀螺旋',{tracks:{rotate:[0,360]}}],
  ],
  [
    [30,'lighten','变淡',{tint:[0,0,35]}],
    [21,'complementary-color','补色',{tint:[180,0,0]}],
    [22,'complementary-color-2','补色 2',{tint:[180,25,20]}],
    [25,'desaturate','不饱和',{tint:[0,-100,0]}],
    [20,'color-wave','彩色波纹',{...font,colorAttribute:'style.color',tracks:{y:[0,-.16,0]}}],
    [33,'vertical-grow','垂直突出',{tracks:{scaleY:[1,1.5,1]}}],
    [23,'contrast','对比色',{tint:[120,25,0]}],
    [36,'shimmer','忽明忽暗',{tracks:{opacity:[1,.35,1,.7,1]}}],
    [19,'color-blend','混色',{tint:[60,20,12]}],
    [10,'bold-flash','加粗闪烁',{...font,style:['style.fontWeight','bold'],tracks:{opacity:[1,.6,1]}}],
    [24,'darken','加深',{tint:[0,0,-30]}],
    [18,'brush-underline','添加下划线',{...font,style:['style.textDecoration','underline']}],
    [16,'brush-color','着色',{...font,colorAttribute:'style.color'}],
  ],
  [
    [28,'grow-with-color','彩色延伸',{...font,colorAttribute:'style.color',tracks:scale(1,1.45)}],
    [32,'teeter','跷跷板',{tracks:{rotate:[0,6,-6,4,-4,0]}}],
    [27,'flicker','闪动',{tracks:{opacity:[1,.18,1,.15,.5,1]}}],
    [26,'flash-bulb','闪现',{tracks:{opacity:[1,.1,1],...scale(1,1.05,1)}}],
  ],
  [
    [14,'blast','爆炸',{tracks:{...scale(1,1.8,.82,1),opacity:[1,.18,1]}}],
    [34,'wave','波浪型',{...font,tracks:{y:[0,-.3,0,.1,0]}}],
    [31,'style-emphasis','样式强调',{...font,style:['style.fontStyle','italic'],tracks:scale(1,1.25,1)}],
    [35,'blink','闪烁',{tracks:{opacity:[1,0,0,1]}}],
    [15,'bold-reveal','加粗展示',{...font,style:['style.fontWeight','bold']}],
  ],
];
function effectGroup(index: number): PptxEffectPreset['group'] {
  if (index === 0 || index === 1 || index === 2 || index === 3) return index;
  throw new RangeError('Invalid effect preset group');
}
export const pptxEffectPresets:readonly PptxEffectPreset[]=Object.freeze([
  ...(['entr','exit'] as const).flatMap(presetClass=>[basic,subtle,moderate,exciting].flatMap((group,index)=>
    group.map(([presetId,name,entrance,exit,recipe])=>{
      const out=presetClass==='exit';
      const key=out?(name==='appear'?'disappear':name.replace(/(-in|-up)$/u,'')+'-out'):name;
      const tracks=out&&recipe?.tracks?Object.fromEntries(Object.entries(recipe.tracks).map(([id,values])=>[id,[...values].reverse()])):recipe?.tracks;
      return Object.freeze({...recipe,key,presetClass,presetId,label:out?exit:entrance,...(tracks ? { tracks } : {}),group:effectGroup(index)});
    }))),
  ...emphasis.flatMap((group,index)=>group.map(([presetId,key,label,recipe])=>Object.freeze({
    ...recipe,key,label,presetClass:'emph' as const,presetId,group:effectGroup(index),
  }))),
]);
// The counter has no standard preset ID. An ordinary upward wipe is the
// portable fallback. The effect property list opts a numeric target into
// counting. A wipe from another producer must remain an ordinary wipe.
export const pptxNumberEffect:PptxEffectPreset=Object.freeze({
  presetId:22,presetSubtype:4,presetClass:'entr',key:'count-up',label:'动态数字',group:0,
  filter:'wipe(up)',textOnly:true,
});
export const pptxNumberProperty='mokrew.count=on';
export function pptxNumericLabel(value:unknown) {
  return typeof value==='string'&&/^[+-]?\d{1,12}(?:\.\d{1,6})?%?$/u.test(value.trim());
}
const byKey=new Map(pptxEffectPresets.map(entry=>[entry.key,entry]));
byKey.set(pptxNumberEffect.key,pptxNumberEffect);
const byId=new Map(pptxEffectPresets.map(entry=>[entry.presetClass+':'+entry.presetId,entry]));
export const pptxEffectPreset=(name:unknown)=>byKey.get(String(name));
export const pptxEffectById=(kind:string,id:number)=>byId.get(kind+':'+id);

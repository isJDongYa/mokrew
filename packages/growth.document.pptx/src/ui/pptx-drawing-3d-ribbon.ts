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
import type { SlideCommand } from './slide-command.js';
import type { OfficeField, OfficeOption, OfficeTools } from '@mokrew/document/ui/office-ribbon';
import { numeric, object, solidColor, stringValue } from '@mokrew/contracts/field-values';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';

const materials: OfficeOption[] = [
  ['warmMatte',['暖色哑光','Warm matte']],['matte',['哑光','Matte']],['plastic',['塑料','Plastic']],['metal',['金属','Metal']],
  ['softmetal',['柔和金属','Soft metal']],['powder',['粉末','Powder']],['translucentPowder',['半透明粉末','Translucent powder']],
  ['dkEdge',['深色边缘','Dark edges']],['softEdge',['柔和边缘','Soft edges']],['clear',['透明','Clear']],['flat',['平面','Flat']],
];
const cameraPresets: OfficeOption[] = [
  ['orthographicFront',['正交正面','Orthographic front']],['isometricTopUp',['等轴上视','Isometric above']],
  ['isometricLeftUp',['等轴左视','Isometric left']],['isometricRightUp',['等轴右视','Isometric right']],
  ['obliqueTopRight',['斜投影右上','Oblique upper right']],['perspectiveFront',['透视正面','Perspective front']],
  ['perspectiveAboveLeftFacing',['左上透视','Perspective above left']],['perspectiveAboveRightFacing',['右上透视','Perspective above right']],
  ['perspectiveRelaxed',['柔和透视','Relaxed perspective']],
];
const bevels: OfficeOption[] = [
  ['none',['无','None']],['circle',['圆形','Circle']],['relaxedInset',['浅内陷','Relaxed inset']],['slope',['坡面','Slope']],
  ['cross',['十字','Cross']],['angle',['角形','Angle']],['softRound',['平滑圆形','Soft round']],['convex',['凸面','Convex']],
  ['coolSlant',['冷斜面','Cool slant']],['divot',['凹槽','Divot']],['riblet',['细棱','Riblet']],
  ['hardEdge',['硬边','Hard edge']],['artDeco',['装饰艺术','Art deco']],
];
const rigs: OfficeOption[] = [
  ['threePt',['三点','Three-point']],['twoPt',['两点','Two-point']],['balanced',['均衡','Balanced']],['soft',['柔和','Soft']],
  ['harsh',['强光','Harsh']],['flood',['泛光','Flood']],['contrasting',['对比','Contrasting']],['morning',['晨光','Morning']],
  ['sunrise',['日出','Sunrise']],['sunset',['日落','Sunset']],['chilly',['微冷','Chilly']],['freezing',['冷光','Freezing']],
  ['flat',['平光','Flat']],['glow',['辉光','Glow']],['brightRoom',['明亮房间','Bright room']],
];
const directions: OfficeOption[] = [
  ['t',['上','Top']],['tr',['右上','Top right']],['r',['右','Right']],['br',['右下','Bottom right']],
  ['b',['下','Bottom']],['bl',['左下','Bottom left']],['l',['左','Left']],['tl',['左上','Top left']],
];
const field = (id: string,label: Caption,value: unknown,fallback = 0): OfficeField =>
  ({ id,label,value:String(typeof value === 'number' ? value : fallback),type:'number' });
const select = (id: string,label: Caption,value: unknown,fallback: string,options: OfficeOption[]): OfficeField => {
  const current = stringValue(value) || fallback;
  const displayed: OfficeOption[] = options.some(([key]) => key === current) ? options : [...options,[current,[current,current]]];
  return { id,label,value:current,options:displayed };
};
const degreeFields = (rotation: Fields) => [
  field('latitude',['俯仰（°）','Pitch (°)'],rotation.latitude),
  field('longitude',['偏航（°）','Yaw (°)'],rotation.longitude),
  field('revolution',['翻滚（°）','Roll (°)'],rotation.revolution),
];
const rotationValues = (v: Record<string,string>) => ({
  latitude:Number(v.latitude),longitude:Number(v.longitude),revolution:Number(v.revolution),
});

export function pptxDrawing3dRibbon(tools: OfficeTools<SlideCommand>, shape: Fields | undefined, editable: boolean,
  command: (kind: string, fields: Fields) => SlideCommand | undefined,
) {
  const appearance = object(shape?.appearance3d), format = object(appearance.format), scene = object(appearance.scene);
  const camera = object(scene.camera), light = object(scene.light);
  const extrusionColor = solidColor(format.extrusionColor) || solidColor(shape?.fill) || '#52687a';
  const contourColor = solidColor(format.contourColor) || '#243748';
  const edit = (aspect: string, settings: Fields | null) => command('setObject3d',{ aspect,settings });
  const unlocked = editable && !object(shape?.locks).noSelect;
  const canRotate = unlocked && !object(shape?.locks).noRot;
  const pickBevel = (which: 'bevelTop' | 'bevelBottom', title: Caption) => {
    const bevel = object(format[which]);
    return tools.form(title,'layers',[
      select('preset',['斜面样式','Bevel style'],bevel.preset,'none',bevels),
      field('width',['宽度（pt）','Width (pt)'],bevel.width,6),
      field('height',['高度（pt）','Height (pt)'],bevel.height,6),
    ],unlocked ? v => edit('format',{ [which]:v.preset === 'none' ? null : {
      preset:v.preset,width:Number(v.width),height:Number(v.height),
    } }) : undefined,'position');
  };
  return tools.group(['三维','3D'], tools.rows([
    tools.form(['三维格式','3D format'],'box',[
      field('depth',['深度位置（pt）','Depth position (pt)'],format.depth),
      field('extrusion',['挤出深度（pt）','Extrusion (pt)'],format.extrusion),
      field('contourWidth',['轮廓宽度（pt）','Contour width (pt)'],format.contourWidth),
      select('material',['材质','Material'],format.material,'warmMatte',materials),
      { id:'extrusionColor',label:['挤出颜色','Extrusion color'],value:extrusionColor,type:'color' },
      { id:'contourColor',label:['轮廓颜色','Contour color'],value:contourColor,type:'color' },
    ],unlocked ? v => edit('format',{
      depth:Number(v.depth),extrusion:Number(v.extrusion),contourWidth:Number(v.contourWidth),material:v.material,
      ...(v.extrusionColor?.toLowerCase() === extrusionColor.toLowerCase() ? {} : {extrusionColor:v.extrusionColor}),
      ...(v.contourColor?.toLowerCase() === contourColor.toLowerCase() ? {} : {contourColor:v.contourColor}),
    }) : undefined,'position'),
    tools.form(['三维旋转','3D rotation'],'rotate-3d',[
      select('preset',['相机预设','Camera preset'],camera.preset,'orthographicFront',cameraPresets),
      ...degreeFields(object(camera.rotation)),
      field('fieldOfView',['视野（°）','Field of view (°)'],camera.fieldOfView,45),
      field('zoom',['相机缩放 (%)','Camera zoom (%)'],camera.zoom,100),
    ],canRotate ? v => edit('rotation',{
      preset:v.preset,...rotationValues(v),fieldOfView:Number(v.fieldOfView),zoom:Number(v.zoom),
    }) : undefined,'position'),
    tools.form(['三维光照','3D lighting'],'sun',[
      select('rig',['光照预设','Lighting preset'],light.rig,'threePt',rigs),
      select('direction',['光源方向','Light direction'],light.direction,'t',directions),
      ...degreeFields(object(light.rotation)),
    ],unlocked ? v => edit('lighting',{ rig:v.rig,direction:v.direction,...rotationValues(v) }) : undefined,'position'),
  ],[
    pickBevel('bevelTop',['顶面斜面','Top bevel']),
    pickBevel('bevelBottom',['底面斜面','Bottom bevel']),
    tools.command(['清除三维格式','Clear 3D format'],'rotate-ccw',unlocked && Object.keys(format).length ? edit('format',null) : undefined),
    tools.command(['重置三维旋转','Reset 3D rotation'],'rotate-ccw',canRotate && (camera.preset !== 'orthographicFront' || numeric(camera.zoom) !== 100)
      && Object.keys(camera).length ? edit('rotation',null) : undefined),
  ]));
}

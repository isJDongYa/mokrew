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
import { wordNodes, type NativeElement } from '../../ast/wordNodes.js';

type Builder = ReturnType<typeof wordNodes>['node'];
type Command = {placement?:string; horizontalOffset?:number; verticalOffset?:number};

// A picture, a shape and a text box share the same placement coordinates.
export function wordDrawingFrame(node: Builder, command: Command, cx: number, cy: number,
  content: NativeElement['children'], effects = false) {
  const inline = command.placement !== 'floating';
  const distances = { distT:0, distB:0, distL:0, distR:0 };
  const offset = (axis: string, value:unknown) => {
    if (typeof value !== 'number' || !Number.isFinite(value) || value < 0 || value > 10000)
      throw new RangeError('Invalid drawing position on the page');
    return node('wp:position' + axis, { relativeFrom:'page' }, [
      node('wp:posOffset', {}, [{kind:'text',value:String(Math.round(value * 12_700))}]),
    ]);
  };
  const children = [
    node('wp:extent', {cx,cy}),
    ...(effects ? [node('wp:effectExtent',{l:0,t:0,r:0,b:0})] : []),
    ...(inline ? [] : [node('wp:wrapNone')]),
    ...content,
  ];
  if (inline) return node('wp:inline', distances, children);
  return node('wp:anchor', { ...distances, simplePos:0, relativeHeight:0, behindDoc:0, locked:0, layoutInCell:1, allowOverlap:1 },
    [node('wp:simplePos', {x:0,y:0}), offset('H', command.horizontalOffset), offset('V', command.verticalOffset), ...children]);
}

export function drawingGeometry(node: Builder, cx: number, cy: number, prst = 'rect') {
  return [
    node('a:xfrm', {}, [node('a:off', {x:0,y:0}), node('a:ext', {cx,cy})]),
    node('a:prstGeom', {prst}, [node('a:avLst')]),
  ];
}

export function wordPicture(node: Builder, command: Command, uri: string, embed: string, id: number, name: string,
  cx: number, cy: number, description?: string) {
  const alt: Record<string,string> = description === undefined ? {name} : {name, descr:description};
  const picture = node('pic:pic', {}, [
    node('pic:nvPicPr', {}, [node('pic:cNvPr',{id:0,...alt}), node('pic:cNvPicPr')]),
    node('pic:blipFill', {}, [node('a:blip',{'r:embed':embed}), node('a:stretch',{},[node('a:fillRect')])]),
    node('pic:spPr',{}, drawingGeometry(node, cx, cy)),
  ]);
  const lock = description === undefined ? [] : [
    node('wp:cNvGraphicFramePr',{},[node('a:graphicFrameLocks',{noChangeAspect:1})]),
  ];
  return node('w:drawing', {}, [wordDrawingFrame(node, command, cx, cy, [
    node('wp:docPr',{id,...alt}), ...lock, node('a:graphic',{},[node('a:graphicData',{uri},[picture])]),
  ], description !== undefined)]);
}

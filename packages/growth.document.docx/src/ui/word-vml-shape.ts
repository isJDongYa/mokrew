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
import type { WordCommand } from '../engine/docxRuntime/wordTypes.js';
import type { WordTools } from './word-tools.js';
import { element } from '@mokrew/workbench/ui/elements';
import { numeric, object, records, stringValue, type Fields } from '@mokrew/contracts/field-values';
import { flag, openWordSettings, unit } from './word-settings.js';

const editableShapes = new WeakMap<Element, Fields>();

function positioned(shape: Fields): boolean {
  const anchor = object(shape.anchor);
  return shape.placement==='floating' && !object(anchor.horizontal).align && !object(anchor.vertical).align
    && Number.isFinite(shape.horizontalOffset) && Number.isFinite(shape.verticalOffset);
}

function paint(color: unknown, opacity: unknown, fallback: string): string {
  const value=stringValue(color);
  const shade=CSS.supports('color',value) ? value : fallback;
  return typeof opacity==='number' && Number.isFinite(opacity)
    ? 'color-mix(in srgb,' + shade + ' ' + Math.min(100,Math.max(0,opacity*100)) + '%, transparent)' : shade;
}

export function renderWordVmlShape(drawing: Fields, label: string, editable=false): HTMLElement {
  const frame=element('span','word-vml-shape');
  frame.dataset.wordVmlShape=stringValue(drawing.drawingId ?? drawing.id);
  frame.setAttribute('role','img');
  frame.setAttribute('aria-label',stringValue(drawing.name)||label);
  const width=drawing.geometry==='line' ? Math.max(0.01,numeric(drawing.width)) : Math.max(1,numeric(drawing.width)||72);
  const height=drawing.geometry==='line' ? Math.max(0.01,numeric(drawing.height)) : Math.max(1,numeric(drawing.height)||36);
  const angle=numeric(drawing.rotation);
  Object.assign(frame.style,{
    display:'inline-block', boxSizing:'border-box', verticalAlign:'baseline',
    width:width+'pt', height:height+'pt',
    borderRadius:drawing.geometry==='oval' ? '50%' : drawing.geometry==='roundrect' ? '12%' : '0',
    backgroundColor:drawing.filled===false ? 'transparent' : paint(drawing.fillColor,drawing.fillOpacity,'#ffffff'),
    border:drawing.stroked===false ? '0' : (numeric(drawing.strokeWidth)||0.75)+'pt solid '+paint(drawing.strokeColor,drawing.strokeOpacity,'#000000'),
    transform:'rotate('+angle+'deg) scale('+(drawing.flipHorizontal ? -1 : 1)+','+(drawing.flipVertical ? -1 : 1)+')',
  });
  // A behind-text shape must not intercept pointer selection in the story.
  const behind=object(drawing.anchor).behindText===true;
  if (behind) frame.style.pointerEvents='none';
  if (drawing.geometry === 'line') {
    const [a,b] = records(drawing.points);
    frame.style.border = 'none';
    frame.style.backgroundColor = 'transparent';
    if (a && b && drawing.stroked !== false) {
      const svg = document.createElementNS('http://www.w3.org/2000/svg','svg');
      const line = document.createElementNS(svg.namespaceURI, 'line');
      svg.style.cssText = 'display:block;width:100%;height:100%;overflow:visible';
      for (const axis of ['x','y']) {
        const delta=numeric(b[axis])-numeric(a[axis]);
        line.setAttribute(axis+'1',delta<0?'100%':'0');
        line.setAttribute(axis+'2',delta>0?'100%':'0');
      }
      line.setAttribute('stroke',paint(drawing.strokeColor,drawing.strokeOpacity,'#000000'));
      line.setAttribute('stroke-width',(numeric(drawing.strokeWidth)||0.75)+'pt');
      svg.append(line);
      frame.append(svg);
    }
  } else if (editable && drawing.drawingId && !drawing.parentDrawingId
    && numeric(drawing.width)>0 && numeric(drawing.height)>0) {
    editableShapes.set(frame,drawing);
    if (positioned(drawing) && !behind) {
      frame.dataset.wordVmlMove='';
      frame.tabIndex=0;
      frame.contentEditable='false';
      frame.style.cursor='move';
    }
  }
  return frame;
}

export function wordVmlResize(target:Element, tools:WordTools, owner:HTMLElement, valid:()=>boolean) {
  const shape = editableShapes.get(target);
  if (!shape) return;
  const width=numeric(shape.width), height=numeric(shape.height);
  const center = positioned(shape);
  return () => openWordSettings(tools,owner,['图形大小与旋转','Shape size and rotation'],[{
    name:['大小','Size'],requireChanges:true,fields:[
      {...unit('width',['宽度 (磅)','Width (pt)'],width,0.001,169093),required:true},
      {...unit('height',['高度 (磅)','Height (pt)'],height,0.001,169093),required:true},
      {...unit('rotation',['旋转 (度)','Rotation (degrees)'],numeric(shape.rotation),-360000,360000),required:true},
      ...(center ? [
        flag('center',['保持中心位置','Keep center fixed'],true),
        {...unit('horizontalOffset',['水平位置 (磅)','Horizontal position (pt)'],numeric(shape.horizontalOffset),-169093,169093),required:true},
        {...unit('verticalOffset',['垂直位置 (磅)','Vertical position (pt)'],numeric(shape.verticalOffset),-169093,169093),required:true},
      ] : []),
    ],
  }], (values,dirty) => {
    if (!valid()) throw new Error(tools.label(['文档已更改，请重新选择图形','The document changed. Select the shape again.']));
    const resize = center && values.center==='true';
    type DrawingEdit = WordCommand<'word.updateDrawing'>;
    const command:{-readonly [K in keyof DrawingEdit]:DrawingEdit[K]} = {kind:'word.updateDrawing',drawingId:stringValue(shape.drawingId)};
    if (dirty.has('width')) {
      command.width=Number(values.width);
      if (resize) command.horizontalOffset=numeric(shape.horizontalOffset)+(width-Number(values.width))/2;
    }
    if (dirty.has('height')) {
      command.height=Number(values.height);
      if (resize) command.verticalOffset=numeric(shape.verticalOffset)+(height-Number(values.height))/2;
    }
    if (dirty.has('rotation')) command.rotation=Number(values.rotation);
    if (dirty.has('horizontalOffset')) command.horizontalOffset=Number(values.horizontalOffset);
    if (dirty.has('verticalOffset')) command.verticalOffset=Number(values.verticalOffset);
    return Object.keys(command).length>2 ? command : undefined;
  });
}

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
import type { SpreadsheetEdit, SheetTools } from './sheet-workbench.js';
import { readSheetLayout } from './sheet-grid-results.js';
import {worksheetShapeGroups} from '@mokrew/xlsx-shared/worksheet-shapes';
import {sheetAxes,sheetDrawingBox} from '@mokrew/document/sheet-layout';
import { button, element } from '@mokrew/workbench/ui/elements';
import { object, stringValue, type Fields } from '@mokrew/contracts/field-values';

import {shapePreview} from './sheet-shape-preview.js';

export function cropGallery(tools:SheetTools,sheet:Fields,drawing:Fields,disabled:boolean,grid:()=>HTMLElement|undefined){
  return tools.action(['裁剪选项','Crop options'],'chevron-down',origin=>{
    const title=(zh:string,en:string)=>tools.label([zh,en]);
    const sheetId=stringValue(sheet.id),drawingId=stringValue(drawing.id),target={sheetId,drawingId};
    const panel=element('div','menu sheet-shape-gallery sheet-picture-crops');
    panel.setAttribute('role','dialog');
    panel.setAttribute('aria-label',title('裁剪选项','Crop options'));
    const slots=element('div','sheet-settings-actions'),body=element('div','sheet-crop-choices');
    const run=(cmd:SpreadsheetEdit)=>{
      tools.app.popups.closeAll();
      tools.app.act(()=>tools.dispatch(cmd));
    };
    const geometry=(pictureShape:string)=>({kind:'sheet.setDrawingAppearance' as const,...target,appearance:{pictureShape}});
    const select=(shapes:boolean)=>{
      shape.setAttribute('aria-pressed',String(shapes));ratio.setAttribute('aria-pressed',String(!shapes));
      body.replaceChildren();
      if(shapes){
        for(const group of worksheetShapeGroups.slice(1)){
          const palette=element('div','sheet-shape-grid');
          for(const tile of group.items){
            if(tile.marker||tile.geometry.endsWith('extBox'))continue;
            const label=title(tile.label,tile.english);
            const item=button(label,()=>run(geometry(tile.geometry)),undefined,'flat-button');
            item.dataset.preset=tile.geometry;item.title=label;
            item.replaceChildren(shapePreview(tile.geometry,24,21));palette.append(item);
          }
          if(palette.childElementCount)body.append(element('strong','',tools.label(group.caption)),palette);
        }
      }else{
        const pane=element('div','sheet-crop-ratios');
        for(const [a,b] of [[1,1],[3,2],[4,3],[5,4],[16,9],[2,3],[3,4],[4,5],[9,16]] as const){
          const option=button(a+':'+b,()=>{
            const img=grid()?.querySelector<HTMLImageElement>('[data-drawing-id="'+CSS.escape(drawingId)+'"] img');
            if(!img?.naturalWidth)return;
            const ratio=a/b,aspect=img.naturalWidth/img.naturalHeight;
            const x=Math.max(0,1-ratio/aspect)/2,y=Math.max(0,1-aspect/ratio)/2;
            const axes=sheetAxes(readSheetLayout(sheet.layout) ?? {});
            const box=sheetDrawingBox(axes,object(drawing.anchor));
            const width=Math.min(box.width,box.height*ratio),height=width/ratio;
            const left=box.start.x+(box.width-width)/2,top=box.start.y+(box.height-height)/2;
            const column=axes.columns.at(left),row=axes.rows.at(top);
            run({kind:'document.batch' as const,commands:[
              {kind:'sheet.setDrawingCrop' as const,...target,crop:{left:x,top:y,right:x,bottom:y}},
              {kind:'sheet.setDrawingAnchor' as const,...target,anchor:{kind:'oneCell',width,height,from:{row,column,
                rowOffset:top-axes.rows.offset(row),columnOffset:left-axes.columns.offset(column)}}},
            ]});
          });
          pane.append(option);
        }
        body.append(pane);
      }
    };
    const shape=button(title('按形状裁剪','Crop to shape'),()=>select(true));
    const ratio=button(title('按比例裁剪','Aspect ratio'),()=>select(false));
    const clear=button(title('重置裁剪','Reset crop'),()=>run({kind:'document.batch' as const,commands:[
      geometry('rect'),{kind:'sheet.setDrawingCrop' as const,...target,crop:{left:0,top:0,right:0,bottom:0}},
    ]}));
    const current=object(drawing.tree).shape;
    clear.disabled=!drawing.crop&&(!current||current==='rect');
    slots.append(shape,ratio);select(true);
    panel.append(slots,body,clear);tools.app.popups.open(origin.getBoundingClientRect(),panel);
  },{disabled,compact:true});
}

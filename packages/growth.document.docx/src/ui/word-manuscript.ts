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
import { numeric, object, stringValue, type Fields } from '@mokrew/contracts/field-values';

export function wordManuscript(tools: WordTools, layout: Fields, editable: boolean, section: (props: Fields) => WordCommand<'word.setSectionLayout'>,
  baseFontSize: number) {
  const grid = object(layout.grid), original = object(grid.manuscript);
  let editedSpace = false;
  const orientation = stringValue(layout.orientation) || 'portrait';
  const direction = stringValue(layout.textDirection) || 'lrTb';
  return tools.form(['稿纸与网格', 'Paper and grid'], 'grid-3x3', [
    { id:'type', label:['网格类型','Grid type'], value:original.rows ? 'manuscript' : stringValue(grid.type) || 'default', options:[
      ['default',['普通纸（无网格）','Plain paper (no grid)']], ['manuscript',['方格稿纸','Manuscript paper']],
      ['lines',['只指定行距','Lines only']], ['linesAndChars',['指定行和字符','Lines and characters']],
      ['snapToChars',['对齐东亚字符','Snap East Asian characters']],
    ] },
    { id:'linePitch', label:['网格行距（pt）','Grid line pitch (pt)'], type:'number', step:'any', value:stringValue(grid.linePitch) || '18' },
    { id:'characterSpace', label:['附加字距（pt）','Additional character spacing (pt)'], type:'number', step:'any', value:String(numeric(grid.characterSpace)/4096) },
    { id:'rows', label:['稿纸行数','Rows'], type:'number', value:stringValue(original.rows) || '20' },
    { id:'columns', label:['稿纸列数','Columns'], type:'number', value:stringValue(original.columns) || '20' },
    { id:'color', label:['稿纸颜色','Grid color'], type:'color', value:'#'+(stringValue(original.color)||'b04040') },
    { id:'direction', label:['稿纸文字方向','Writing direction'], value:direction.startsWith('tb') ? 'tbRl':'lrTb',
      options:[['lrTb',['横排','Horizontal']],['tbRl',['竖排','Vertical']]] },
    { id:'orientation', label:['稿纸页面方向','Paper orientation'], value:orientation,
      options:[['portrait',['纵向','Portrait']],['landscape',['横向','Landscape']]] },
  ], editable ? values => {
    const {type,linePitch,characterSpace} = values;
    const space = editedSpace ? Math.round(Number(characterSpace)*4096) : grid.characterSpace;
    if (type !== 'manuscript') return section({
      ...(original.rows ? {orientation:original.previousOrientation,textDirection:original.previousDirection} : {}),
      grid:type === 'default' ? null : { type, linePitch:Number(linePitch),
        ...(space!==undefined && (type!=='lines'||grid.type==='lines') ? {characterSpace:space} : {}) },
    });
    const margins = object(layout.margins);
    const rows = Number(values.rows), columns = Number(values.columns);
    let width = numeric(layout.width)||595.3, height = numeric(layout.height)||841.9;
    if (orientation !== values.orientation) [width,height] = [height,width];
    const cellWidth = (width - numeric(margins.left??36) - numeric(margins.right??36))/columns;
    const cellHeight = (height - numeric(margins.top??36) - numeric(margins.bottom??36))/rows;
    const vertical = values.direction === 'tbRl';
    return section({ orientation:values.orientation, textDirection:values.direction,
      grid:{type:'linesAndChars', linePitch:vertical ? cellWidth : cellHeight,
        // The grid stores the increment relative to the default paragraph font.
        characterSpace:Math.round(((vertical ? cellHeight : cellWidth)-baseFontSize)*4096),
        manuscript:{ rows, columns, color:stringValue(values.color).slice(1).toUpperCase(),
          previousOrientation:original.previousOrientation??orientation, previousDirection:original.previousDirection??direction } } });
  } : undefined, 'element', (form, read) => {
    const controls = Array.from(form.querySelectorAll<HTMLInputElement|HTMLSelectElement>('input,select'));
    editedSpace = false;
    const markEdited = () => { editedSpace = true };
    controls[2]?.addEventListener('input',markEdited);
    controls[2]?.addEventListener('change',markEdited);
    for (const input of controls.slice(3,5)) if (input instanceof HTMLInputElement) {
      input.min='1'; input.max='100'; input.step='1'; input.required=true;
    }
    const sync = () => {
      const manuscript = read().type === 'manuscript';
      controls.forEach((input,index) => {
        if (!index) return;
        input.disabled = index < 3 ? manuscript : !manuscript;
        if (input.parentElement) input.parentElement.style.display = input.disabled ? 'none' : '';
      });
    };
    form.addEventListener('change',sync);
    sync();
    return undefined;
  });
}

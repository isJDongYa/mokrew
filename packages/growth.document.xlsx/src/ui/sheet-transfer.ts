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
import { readOpened } from './sheet-action-results.js';
import { finite, flag, isObject, reader, shape, text as checkedText } from '@mokrew/contracts/response-checks';
import { optionalField, object as obj, records as list, stringValue as text, type Fields } from '@mokrew/contracts/field-values';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import { openPathPicker } from '@mokrew/workbench/ui/path-picker';
import type { Tab } from '@mokrew/workbench/workbench';
import { availableWorksheetName, worksheetNameIssue } from '@mokrew/xlsx-shared/worksheet-name';
import type { SelectionHost } from './sheet-workbench.js';

type TransferHost = Pick<SelectionHost,'app'|'grid'|'sheets'|'pending'|'write'|'commitInput'|'document'>;
type Destination = { id: string; revision: number; dirty: boolean };

const destination = shape<Destination>({ id:checkedText, revision:finite, dirty:flag });
const readDestination = reader(destination, 'destination workbook');
const readPreview = reader(shape({ document:destination, content:isObject }), 'destination workbook preview');

export function createSheetTransfer(context: TransferHost, tab: Tab,
  scope: {id: string; workspace: Tab['workspaceId']}, lifetime: AbortSignal) {
  const { app, sheets } = context;
  const local = (caption: Caption) => officeLabel(app, caption);
  return function copySheetToWorkbook(sheetId: string,anchor: HTMLElement,move=false): void {
    const location = anchor.getBoundingClientRect();
    let destination: {path:string; source:NonNullable<TransferHost["document"]>; target:Destination; names:Fields[]; sheetName:string} | undefined;
    openPathPicker(app, {
      kind: 'file', title: local(move?['移动到工作簿','Move to workbook']:['复制到工作簿', 'Copy to workbook']), ...optionalField('workspace', scope.workspace), accept: app.tr('confirm'),
      confirm: async ([path]) => {
        if (!/\.(?:xlsx|xlsm|xltx|xltm)$/iu.test(path)) throw new Error(local(['请选择 Excel 工作簿','Choose an Excel workbook']));
        if (lifetime.aborted) return;
        await context.commitInput(true);
        await context.pending;
        const source = context.document;
        if (!source || lifetime.aborted) return;
        const sheet = sheets().find(item=>item.id===sheetId);
        if (!sheet || context.grid?.hasDraft()) throw new Error(local(['请先确认源工作表中的输入','Finish entering data in the source worksheet first']));
        const target = await app.api('document.open',{ ...scope,path, editor: Boolean(tab.localFile) }).then(readOpened);
        if (target.id===source.id) throw new Error(local(['请选择另一个工作簿','Choose another workbook']));
        const view = await app.api('document.preview',{...scope,id:target.id,view:'workbench'}).then(readPreview);
        const workbook = obj(view.content.workbook);
        if (obj(workbook.protection).lockStructure===true) throw new Error(local([
          '目标工作簿结构受保护','Destination workbook structure is protected',
        ]));
        destination={path,source,target:view.document,names:list(workbook.sheets),sheetName:text(sheet.name)};
      },
      accepted: () => {
        if (!destination || lifetime.aborted) return;
        const {path,source,target,names,sheetName} = destination;
        const used = new Set(names.map(item=>text(item.name).toLocaleLowerCase('und')));
        app.form(location,[
          {id:'name',label:local(['新工作表名','New worksheet name']),value:availableWorksheetName(sheetName,used)},
          {id:'position',label:local(['插入位置','Insert position']),value:String(names.length),options:[
            ...names.map((item,index)=>({value:String(index),label:local(['在 '+text(item.name)+' 之前','Before '+text(item.name)])})),
            {value:String(names.length),label:local(['所有工作表之后','After all worksheets'])},
          ]},
          {id:'state',label:local(['可见状态','Visibility']),value:'visible',options:[
            {value:'visible',label:local(['可见','Visible'])},{value:'hidden',label:local(['隐藏','Hidden'])},
          ]},
        ],async values=>{
          const name = values.name?.trim() ?? '';
          if (worksheetNameIssue(name) || used.has(name.toLocaleLowerCase('und'))) {
            throw new Error(local(['请输入唯一且有效的工作表名','Enter a unique valid worksheet name']));
          }
          const address = {...scope,id:target.id};
          const latest = await app.api('document.status',address).then(readDestination);
          if (lifetime.aborted || context.document?.id!==source.id || context.document.revision!==source.revision || latest.revision!==target.revision) {
            throw new Error(local(['工作簿已修改，请重新预览复制位置','A workbook changed. Open the copy preview again.']));
          }
          if (move && latest.dirty) throw new Error(local([
            '目标工作簿有未保存的更改，请先保存后再移动。','Save pending changes in the destination before moving a sheet.',
          ]));
          const copied=await app.api('document.command',{...address,revision:latest.revision,editOnApply:true,command:{kind:'workbook.copyWorksheetFrom',
            sourceId:source.id,sourceRevision:source.revision,sheetId,name,position:Number(values.position),state:values.state}}).then(readDestination);
          if (move) {
            // Never remove the source until the destination's exact revision has reached disk.
            const saved=await app.api('document.save',{...address,revision:copied.revision}).then(readDestination);
            if (saved.id !== copied.id || saved.dirty || lifetime.aborted || context.document?.mode!=='edit' || context.document.id!==source.id ||
                context.document.revision!==source.revision || context.grid?.hasDraft()) {
              throw new Error(local(['目标已收到副本，工作簿已变化，未移除源表。','Sheet copied. The workbook changed, so the source was retained.']));
            }
            await context.write({kind:'workbook.deleteSheet',sheetId});
          }
          if (!lifetime.aborted) await app.openPath(path,tab.workspaceId,undefined,tab);
        },local(move?['保存目标并移动工作表','Save destination and move worksheet']:['复制工作表','Copy worksheet']));
      },
    });
  }
}
